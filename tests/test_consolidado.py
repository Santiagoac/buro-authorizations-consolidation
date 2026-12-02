"""Consolidado por producto, historial de reportes y resumen de calendario (datos sintéticos)."""
from __future__ import annotations

import csv
import io
import zipfile
from datetime import datetime

from docx import Document

from bdc import config as config_mod
from bdc import consolidado as cons_mod
from bdc import correo
from bdc.bitacora import Bitacora, llave_de
from bdc.lectores import leer_pendientes
from bdc.resumen import resumen, totales

from test_conciliador import _conc, csv_layout, escenario, fila, xlsx_pf, xlsx_pm  # noqa: F401


def _cfg(tmp_path):
    return config_mod.cargar(config_mod.RAIZ / "tests" / "config_prueba.yaml")


def _csv_de_zip(datos):
    z = zipfile.ZipFile(io.BytesIO(datos))
    return list(csv.reader(io.StringIO(z.read(z.namelist()[0]).decode("utf-8-sig"))))


def test_consolidado_pf_usa_folio_de_buro_y_normaliza_si(escenario):  # noqa: F811
    d = dict(escenario)
    d["2026-08-prospector.csv"] = csv_layout([
        fila(10, "11111111-aaaa-4bbb-8ccc-d", "15/08/2026", "ANA", "PEREZ", "LOPEZ", "PELA900101AB1")[:11] + ["S", "S", "", ""],
    ])
    _, conc = _conc(list(d.items()))
    cons = cons_mod.armar(conc, "prospector_pf", set())
    assert cons.total == 1 and cons.folios == ["1"]
    f = cons.filas[0]
    assert f[11] == f[12] == "Si"
    assert f[14] == "1"  # folio de consulta BC vacío → se llena con el Folio de Buró


def test_probables_pf_fuera_salvo_que_se_pidan(escenario):  # noqa: F811
    _, conc = _conc(escenario)
    assert [r[0] for r in cons_mod.armar(conc, "prospector_pf", set()).fuera].count("PROBABLE") == 1
    assert cons_mod.armar(conc, "prospector_pf", set(), incluir_probables_pf=True).total == 2


def test_consolidado_pm_probable_usa_folio_de_buro(escenario):  # noqa: F811
    d = dict(escenario)
    d["pm.xlsx"] = xlsx_pm([("123450001", "GRUAS FICTICIAS SA DE CV", datetime(2024, 10, 11), "GFI210101AA1")])
    _, conc = _conc(list(d.items()))
    cons = cons_mod.armar(conc, "pm", set())
    assert cons.total == 1 and cons.folios == ["0123450001"]
    assert cons.filas[0][1] == cons.filas[0][14] == "0123450001"
    assert len(cons.ajustes) == 1


def test_consolidado_excluye_lo_enviado(escenario):  # noqa: F811
    _, conc = _conc(escenario)
    cons = cons_mod.armar(conc, "prospector_pf", set())
    ya = set(cons.llaves())
    otra = cons_mod.armar(conc, "prospector_pf", ya)
    assert otra.total == 0 and otra.ya_enviadas == 1


def test_generar_y_partir_layout(escenario, tmp_path):  # noqa: F811
    _, conc = _conc(escenario)
    cfg = _cfg(tmp_path)
    cons = cons_mod.armar(conc, "informe_pf", set())
    archivos = cons_mod.generar(cons, cfg, pdf=False)
    assert "layout_PF_InformeBuro_consolidado.zip" in archivos
    doc = Document(io.BytesIO(archivos["carta_responsiva_nip_PF_InformeBuro_consolidado.docx"]))
    texto = "\n".join(p.text for p in doc.paragraphs)
    assert "Analista Ficticio PF" in texto and "Dun and Bradstreet" not in texto
    assert "4" in texto.split("A continuación se listan los registros:")[1]  # folio, no nombre
    assert "SOTO" not in texto
    filas = _csv_de_zip(archivos["layout_PF_InformeBuro_consolidado.zip"])
    assert len(filas) == 2

    # Partido: con un límite mínimo cada fila queda en su propio zip y cada correo lleva la carta.
    cons.filas = cons.filas * 3
    cons.folios = cons.folios * 3
    zips = cons_mod.layouts_zip(cons, max_bytes=1)
    assert len(zips) == 3 and all("parte" in n for n in zips)
    mails = cons_mod.correos({**zips, "carta.pdf": b"%PDF"})
    assert len(mails) == 3 and all("carta.pdf" in m for m in mails)
    msg = correo.armar_correo_consolidado(cons, cfg, mails[0], 1, 3)
    assert "(1 de 3)" in msg["Subject"] and "el consolidado (" in msg.get_body().get_content()


def test_historial_y_resumen(escenario, tmp_path):  # noqa: F811
    _, conc = _conc(escenario)
    bit = Bitacora(tmp_path / "b.sqlite")
    viejo = leer_pendientes(xlsx_pf([("9", "FF00000003", "YA SE FUE ", "ffffffff-0000-0000-0000-0",
                                       datetime(2026, 7, 3), "YASF1")]), "viejo.xlsx")
    assert bit.registrar_reporte(viejo, datetime(2026, 10, 1))
    assert not bit.registrar_reporte(viejo, datetime(2026, 10, 1))  # idempotente
    cons = cons_mod.armar(conc, "prospector_pf", set())
    cons_mod.marcar_enviado(bit, cons, nota="prueba")

    vigentes = {llave_de(r.requerida) for l in conc.lotes for r in l.resultados}
    reportadas = bit.reportadas("PF", vigentes)
    assert list(reportadas.values()) == ["2026-07"]
    enviadas = set(bit.enviadas())
    listas = set(cons_mod.armar(conc, "informe_pf", enviadas).llaves())
    res = resumen(conc, listas, enviadas & vigentes, reportadas, {"FF00000003": "prospector_pf", "FF00000001": "informe_pf",
                                                                   "CM00000001": "pm"})
    p = totales(res, "prospector_pf")
    assert (p["en_revision"], p["revisar"], p["sin_layout"], p["reportada"]) == (1, 2, 1, 1)
    assert totales(res, "informe_pf")["lista"] == 1


def test_probable_pf_va_con_datos_de_buro(escenario):  # noqa: F811
    # Folio 2: Buró consultó "aaaaaaaa-…" el 15/08; Moffin tiene a la misma persona con otra transacción el 16/08.
    _, conc = _conc(escenario)
    cons = cons_mod.armar(conc, "prospector_pf", set(), incluir_probables_pf=True)
    f = next(x for x in cons.filas if x[1] == "aaaaaaaa-0000-0000-0000-0")
    assert f[2] == "15/08/2026" and f[14] == "2"  # fecha y folio de Buró
    assert f[3:7] == ["LUIS", "GARCIA", "RUIZ", "GARL800101XX1"]  # nombre y RFC de Moffin
    assert len(cons.ajustes) == 1 and cons.ajustes[0][1] == "dddddddd-1111-1111-1111-1"


def test_rechazadas_vuelven_a_estar_por_mandar(escenario, tmp_path):  # noqa: F811
    _, conc = _conc(escenario)
    bit = Bitacora(tmp_path / "b.sqlite")
    cons = cons_mod.armar(conc, "prospector_pf", set())
    cons_mod.marcar_enviado(bit, cons)
    assert cons_mod.armar(conc, "prospector_pf", set(bit.enviadas())).total == 0
    bit.marcar_rechazadas(cons.llaves(), nota="fecha distinta")
    assert cons_mod.armar(conc, "prospector_pf", set(bit.enviadas())).total == 1


def test_carta_no_comprobada(escenario, tmp_path):  # noqa: F811
    from bdc import no_comprobada as nc

    _, conc = _conc(escenario)
    regs = nc.registros_no_encontradas(conc, "prospector_pf", set())
    assert [r[0] for r in regs] == ["3"]
    d = nc.datos_desde_config(_cfg(tmp_path), "PF", regs)
    texto = "\n".join(p.text for p in Document(nc.generar_docx(d, tmp_path / "c.docx")).paragraphs)
    assert "Lic. Persona Ficticia" in texto and "PERSONAS FÍSICAS" in texto and "Representante legal" in texto
    assert "no será entregado debido a que" in texto
    assert nc.generar_pdf(d, tmp_path / "c.pdf").stat().st_size > 1000
