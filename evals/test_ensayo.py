"""Ensayo de punta a punta con datos ficticios: si pasa, la herramienta funciona en esta computadora.

    PYTHONPATH="$PWD:$PWD/tests" .venv/bin/python -m pytest -q evals

Recorre lo mismo que una auditoría real: checklist vacío → configurar → cargar Buró y layouts →
conciliar → armar consolidado por producto → carta + zip → registrar envío → ya no se vuelve a mandar.
"""
from __future__ import annotations

import csv
import io
import shutil
import zipfile
from pathlib import Path

from docx import Document

from bdc import config as config_mod
from bdc import consolidado as cons_mod
from bdc import preparacion as prep
from bdc.biblioteca import Biblioteca, leer_layout_guardado, leer_reporte_guardado
from bdc.bitacora import Bitacora
from bdc.cruce import conciliar
from bdc.lectores import combinar_reportes

from test_conciliador import escenario  # noqa: F401  (datos sintéticos de las pruebas)

PRUEBA = config_mod.RAIZ / "tests" / "config_prueba.yaml"


def _filas_zip(datos: bytes):
    z = zipfile.ZipFile(io.BytesIO(datos))
    return list(csv.reader(io.StringIO(z.read(z.namelist()[0]).decode("utf-8-sig"))))[1:]


def test_checklist_sin_configurar_pide_lo_basico(tmp_path):
    cfg = config_mod.cargar(tmp_path / "no-existe.yaml")
    faltan = {p.id for p in prep.bloqueantes(prep.revisar_config(cfg, existe_archivo=False))}
    assert {"config_yaml", "empresa", "ciudad", "claves", "carta_firmante", "carta_vobo"} <= faltan
    assert all(p.como for p in prep.revisar_config(cfg, existe_archivo=False) if not p.ok)


def test_auditoria_completa(escenario, tmp_path):  # noqa: F811
    # 1. Configuración (lo que la persona da en el onboarding)
    shutil.copy(PRUEBA, tmp_path / "config.yaml")
    shutil.copy(PRUEBA.parent / "logo_prueba.png", tmp_path / "logo_prueba.png")
    cfg = config_mod.cargar(tmp_path / "config.yaml")
    assert not prep.bloqueantes(prep.revisar_config(cfg, existe_archivo=True))

    # 2. Insumos: reportes de Buró y layouts de Moffin
    bib = Biblioteca(tmp_path / "insumos")
    assert {p.id for p in prep.bloqueantes(prep.revisar_insumos(tmp_path / "insumos", cfg))} == {"reporte_buro", "layouts"}
    for nombre, datos in escenario:
        if nombre.endswith(".xlsx"):
            res, _ = bib.agregar_reporte(nombre, datos)
        else:
            res = bib.agregar_layout(nombre, datos)
        assert res.ok, res.mensaje
    puntos = {p.id: p for p in prep.revisar_insumos(tmp_path / "insumos", cfg)}
    assert puntos["reporte_buro"].ok and puntos["layouts"].ok and puntos["claves_conocidas"].ok
    assert not puntos["layouts_completos"].ok and "2023-10" in puntos["layouts_completos"].detalle

    # 3. Conciliación
    reqs = combinar_reportes([leer_reporte_guardado(r) for r in bib.reportes()])
    conc = conciliar(reqs, [leer_layout_guardado(l) for l in bib.archivos_layout()], cfg["claves"], **cfg["cruce"])

    # 4. Consolidado por producto: carta con folios + zip con el layout
    bit = Bitacora(tmp_path / "bitacora.sqlite")
    totales = {}
    for producto in ("prospector_pf", "informe_pf", "pm"):
        cons = cons_mod.armar(conc, producto, set(bit.enviadas()), incluir_probables_pf=True)
        archivos = cons_mod.generar(cons, cfg, pdf=True)
        zips = [n for n in archivos if n.endswith(".zip")]
        assert len(zips) == 1 and any(n.endswith(".pdf") for n in archivos)
        assert len(_filas_zip(archivos[zips[0]])) == cons.total
        docx = next(n for n in archivos if n.endswith(".docx"))
        doc = Document(io.BytesIO(archivos[docx]))
        texto = "\n".join([p.text for p in doc.paragraphs] + [c.text for t in doc.tables for r in t.rows for c in r.cells])
        assert "Persona Facultada Ficticia" in texto and "Ciudad de Prueba" in texto
        assert all(f in texto for f in cons.folios)
        totales[producto] = cons.total
        cons_mod.marcar_enviado(bit, cons, nota="ensayo")
    assert totales == {"prospector_pf": 2, "informe_pf": 1, "pm": 1}

    # 5. Lo enviado no se vuelve a mandar
    for producto in totales:
        assert cons_mod.armar(conc, producto, set(bit.enviadas()), incluir_probables_pf=True).total == 0
