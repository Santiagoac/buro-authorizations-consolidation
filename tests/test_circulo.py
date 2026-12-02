"""Círculo de Crédito: layout NIP de firmas pendientes. Solo datos ficticios."""
from __future__ import annotations

import io
from datetime import date

import openpyxl
import pytest

from bdc import circulo
from bdc.cli import main as cli_main
from bdc.lectores import ErrorInsumo

ENC_PEND = ["Número otorgante", "Nombre del otorgante", "Folio cdc", "Nombre del cliente", "RFC", "Fecha de consulta",
            "Estatus", "Producto", "Número de firma", "Folio otorgante", "Usuario", "Tipo expediente",
            "Días Vencimiento", "Motivo rechazo"]


def xlsx_pendientes(filas, otorgante="000123"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([None, "LISTA DE CONSULTAS PENDIENTES", None, None, None, None, None, "Fecha creación reporte: ", None,
               "01-02-2026 09:30:00"])
    ws.append(["Año", "", "Fecha inicio", "01-02-2022", "Fecha fin", "23-11-2026"])
    ws.append([])
    ws.append(ENC_PEND)
    for folio, nombre, rfc, consulta, fo in filas:
        ws.append([otorgante, "EMPRESA FICTICIA", folio, nombre, rfc, consulta, "PENDIENTE DE AUDITAR", "REPORTE",
                   "API", fo, "USR0001", "Consultas", "0", "- "])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def csv_evidencia(filas):
    enc = circulo.COLUMNAS + ["Folio otorgante (para buscar en Moffin)", "ESTATUS_MOFFIN"]
    lineas = [",".join(enc)]
    for f in filas:
        lineas.append(",".join(f))
    return ("\n".join(lineas) + "\n").encode("utf-8")


def ev(folio, f_ap, h_ap, nombre, rfc, f_c, h_c, conf="SI", fo="", estatus="ENCONTRADA_Y_AUTORIZADA"):
    return [folio, f_ap, h_ap, nombre, rfc, "CALLE 1", "CENTRO", "CIUDAD FICTICIA", "EDO", "PF", "USR0001",
            f_c, h_c, conf, conf, conf, fo, estatus]


@pytest.fixture
def insumos():
    pend = xlsx_pendientes([
        ("1000000001", "PERSONA UNO FICTICIA", "XAXX010101AB1", "2026-01-15 10:01:00", "API0000000001"),
        ("1000000002", "PERSONA  DOS FICTICIA", "XAXX010101AB2", "2026-01-15 11:01:00", "API0000000002"),
        ("1000000003", "PRUEBA TRES", "XAXX0101", "2025-02-03 09:00:00", "API0000000003"),
        ("1000000004", "PERSONA CUATRO", "XAXX010101AB4", "2026-01-16 12:01:00", "API0000000004"),
        ("1000000005", "PERSONA CINCO", "XAXX010101AB5", "2026-01-16 10:00:00", "API0000000005"),
        ("1000000006", "PERSONA SEIS", "XAXX010101AB6", "2026-01-16 11:00:00", "API0000000006"),
    ])
    evid = csv_evidencia([
        ev("1000000001", "2026/01/15", "10:00:57", "PERSONA UNO FICTICIA", "XAXX010101AB1", "2026/01/15", "10:01:00"),
        # Confirmaciones vacías: solo entran si la empresa lo confirma.
        ev("1000000002", "2026/01/15", "11:00:57", "PERSONA  DOS FICTICIA", "XAXX010101AB2", "2026/01/15", "11:01:00",
           conf=""),
        ev("1000000003", "", "", "PRUEBA TRES", "XAXX0101", "2025/02/03", "09:00:00", estatus="NO_ENCONTRADA"),
        # Sin folio CDC en la evidencia: se cruza por folio otorgante.
        ev("", "2026/01/16", "12:00:58", "PERSONA CUATRO", "XAXX010101AB4", "2026/01/16", "12:01:00",
           fo="API0000000004"),
        # Aprobación posterior a la consulta: no puede ir.
        ev("1000000005", "2026/01/16", "10:00:05", "PERSONA CINCO", "XAXX010101AB5", "2026/01/16", "10:00:00"),
    ])
    return circulo.leer_pendientes_cdc(pend, "000123_Reporte.xlsx"), circulo.leer_evidencia_cdc(evid, "ev.csv")


def test_lee_reporte_de_pendientes(insumos):
    rep, _ = insumos
    assert rep.otorgante == "000123" and len(rep.pendientes) == 6
    p = rep.pendientes[0]
    assert (p.folio, p.fecha, p.hora, p.folio_otorgante) == ("1000000001", "2026/01/15", "10:01:00", "API0000000001")
    assert p.motivo_rechazo == ""
    assert rep.fecha_generacion == "01-02-2026 09:30:00"


def test_armar_sin_completar(insumos):
    rep, ev_ = insumos
    ent = circulo.armar(rep, ev_)
    assert [f["FOLIO_CDC"] for f in ent.filas] == ["1000000001", "1000000004"]
    motivos = {s.pendiente.folio: s.motivo for s in ent.sin_evidencia}
    assert "confirmaciones" in motivos["1000000002"]
    assert "NO_ENCONTRADA" in motivos["1000000003"]
    assert "posterior" in motivos["1000000005"]
    assert "No está" in motivos["1000000006"]
    assert circulo.validar(ent.filas) == []


def test_completar_confirmaciones_y_excluir(insumos):
    rep, ev_ = insumos
    ent = circulo.armar(rep, ev_, completar_confirmaciones=True, excluir=["1000000003"])
    assert [f["FOLIO_CDC"] for f in ent.filas] == ["1000000001", "1000000002", "1000000004"]
    assert [p.folio for p in ent.excluidas] == ["1000000003"]
    # El nombre va tal cual lo registró Círculo (doble espacio incluido).
    assert ent.filas[1]["NOMBRE_CLIENTE"] == "PERSONA  DOS FICTICIA"
    assert all(f[k] == "SI" for f in ent.filas for k in circulo.CONFIRMACIONES)
    assert any("SI" in a for a in ent.avisos)


def test_nombre_de_archivo():
    assert circulo.nombre_archivo("123", date(2026, 11, 25), "PF", 1) == "000123261125PF01.xlsx"
    assert circulo.nombre_archivo("004321", date(2027, 1, 5), "PM", 12, "csv") == "004321270105PM12.csv"
    with pytest.raises(ValueError):
        circulo.nombre_archivo("1234567", date(2026, 1, 1))


def test_generar_layout_en_texto(insumos, tmp_path):
    rep, ev_ = insumos
    ent = circulo.armar(rep, ev_)
    out = circulo.generar(ent, tmp_path, fecha_envio=date(2026, 11, 25))
    assert out["layout"].name == "000123261125PF01.xlsx"
    ws = openpyxl.load_workbook(out["layout"]).active
    filas = list(ws.iter_rows(values_only=True))
    assert list(filas[0]) == circulo.COLUMNAS
    assert len(filas) == 3 and all(isinstance(c, str) for f in filas for c in f)
    assert filas[1][1] == "2026/01/15" and filas[1][2] == "10:00:57"
    assert out["sin_evidencia"].exists()


def test_validar_detecta_errores():
    f = {k: "SI" for k in circulo.COLUMNAS}
    f.update(FOLIO_CDC="123", FECHA_APROBACION_DE_CONSULTA="2026-01-15", HORA_APROBACION_DE_CONSULTA="1:00",
             FECHA_CONSULTA="2026/01/15", HORA_CONSULTA="10:00:00", TIPO_CONSULTA="PF", NOMBRE_CLIENTE="X")
    errores = circulo.validar([f])
    assert any("10 dígitos" in e for e in errores) and any("AAAA/MM/DD" in e for e in errores)


def test_rechaza_archivos_que_no_son_de_circulo():
    with pytest.raises(ErrorInsumo):
        circulo.leer_pendientes_cdc(b"a,b\n1,2\n", "otro.csv")
    with pytest.raises(ErrorInsumo):
        circulo.leer_evidencia_cdc(b"FOLIO_CDC,RFC\n1,2\n", "incompleto.csv")


def test_cli(insumos, tmp_path, capsys):
    pend = tmp_path / "pend.xlsx"
    pend.write_bytes(xlsx_pendientes([("1000000001", "PERSONA UNO FICTICIA", "XAXX010101AB1", "2026-01-15 10:01:00",
                                       "API0000000001")]))
    evid = tmp_path / "ev.csv"
    evid.write_bytes(csv_evidencia([ev("1000000001", "2026/01/15", "10:00:57", "PERSONA UNO FICTICIA",
                                       "XAXX010101AB1", "2026/01/15", "10:01:00")]))
    cli_main(["circulo", "-p", str(pend), "-e", str(evid), "-o", str(tmp_path / "out")])
    salida = capsys.readouterr().out
    assert "En layout NIP:   1" in salida
    assert len(list((tmp_path / "out").glob("000123*PF01.xlsx"))) == 1
