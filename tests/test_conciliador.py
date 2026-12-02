"""Pruebas con datos sintéticos (nunca datos reales: traen PII)."""
from __future__ import annotations

import io
from datetime import date, datetime

import openpyxl
import pytest
from docx import Document

from bdc import config as config_mod
from bdc.cruce import CRUZADA, LOTE_LISTO, LOTE_PARCIAL, NO_ENCONTRADA, PROBABLE, SIN_LAYOUT, conciliar
from bdc.lectores import ErrorInsumo, clasificar_archivos, leer_layout, leer_pendientes, producto_de_transaccion
from bdc.paquetes import generar_todo

ENC_LAYOUT = ("No.,No. transaccion,Fecha de autorizacion,Nombre (s),Paterno,Materno,RFC,Calle - No.,Colonia,"
              "Ciudad,Edo.,Ingreso nuevamente de NIP,Respuesta a leyenda de autorizacion,Cuenta,No. folio de consulta BC")
CONFIG_PRUEBA = config_mod.RAIZ / "tests" / "config_prueba.yaml"
CLAVES = {"FF00000003": "prospector_pf", "FF00000001": "informe_pf", "CM00000001": "pm"}


def xlsx_pf(filas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Reporte de Listado / Conciliación P. FISICAS"])
    ws.append([])
    ws.append(["Fecha de Generación:", "19/10/2026", "Generado por:", "PRUEBA", "Total de resultados:", str(len(filas))])
    ws.append(["Folio", "Clave", "Empresa Comercial", "Nombre", "Referencia", "Fecha Consulta", "Tipo", "Estatus",
               "Dias", "Fecha Recepción", "RFC", "Usuario"])
    for folio, clave, nombre, ref, fecha, rfc in filas:
        ws.append([folio, clave, "EMPRESA", nombre, ref, fecha, "PRO", "PENDIENTE", "10", " ", rfc, "USUARIO PRUEBA"])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def xlsx_pm(filas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Reporte de Listado / Conciliación P. MORALES"])
    ws.append([])
    ws.append(["Fecha de Generación:", "16/OCT/2026", "Generado por:", "PRUEBA", "Total de resultados:", float(len(filas))])
    ws.append(["Id Consulta", "Clave", "Empresa Comercial", "Nombre", "Usuario", "Fecha Consulta", "RFC", "Estatus",
               "Dias", "Fecha Recepción", "Tipo", "Clave usuario", "Estatus clave"])
    for idc, nombre, fecha, rfc in filas:
        ws.append([idc, "CM00000001", "EMPRESA", nombre, "USUARIO", fecha, rfc, "PENDIENTE", "5", " ", "RCO", "X", "10"])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def csv_layout(filas, bom=True):
    lineas = [ENC_LAYOUT] + [",".join(f) for f in filas]
    datos = ("\n".join(lineas) + "\n").encode("utf-8")
    return (b"\xef\xbb\xbf" if bom else b"") + datos


def fila(no, trans, fecha, nombre, paterno, materno, rfc, folio=""):
    return [str(no), trans, fecha, nombre, paterno, materno, rfc, "CALLE 1", "CENTRO", "GDL", "JAL", "Si", "Si", "", folio]


@pytest.fixture
def escenario():
    ago = datetime(2026, 8, 15)
    pf = xlsx_pf([
        ("1", "FF00000003", "PEREZ LOPEZ ANA ", "11111111-aaaa-4bbb-8ccc-d", ago, "PELA900101AB1"),        # cruza
        ("2", "FF00000003", "GARCIA RUIZ LUIS ", "aaaaaaaa-0000-0000-0000-0", ago, "GARL800101XX1"),       # probable
        ("3", "FF00000003", "NADIE NUNCA JUAN ", "bbbbbbbb-0000-0000-0000-0", ago, "NANJ700101XX1"),       # no encontrada
        ("4", "FF00000001", "SOTO MORA EVA ", "0123456789abcdef012345678", ago, "SOME910101XX1"),          # cruza informe
        ("5", "FF00000003", "VIEJO CASO OTRO ", "cccccccc-0000-0000-0000-0", datetime(2023, 10, 6), "VICO1"),  # sin layout
    ])
    pm = xlsx_pm([("123450001", "GRUAS FICTICIAS SA DE CV", ago, "GFI210101AA1")])
    prospector = csv_layout([
        fila(10, "11111111-aaaa-4bbb-8ccc-d", "15/08/2026", "ANA", "PEREZ", "LOPEZ", "PELA900101AB1"),
        fila(11, "dddddddd-1111-1111-1111-1", "16/08/2026", "LUIS", "GARCIA", "RUIZ", "GARL800101XX1"),
        fila(12, "eeeeeeee-2222-2222-2222-2", "20/08/2026", "NO", "REQUERIDO", "NUNCA", "NORN000101XX1"),
        fila(13, "", "20/08/2026", " ", "", "", ""),
    ])
    informe = csv_layout([fila(20, "0123456789abcdef012345678", "15/08/2026", "EVA", "SOTO", "MORA", "SOME910101XX1", "9000000001")])
    pm_lay = csv_layout([fila(30, "0123450001", "15/08/2026", "GRUAS FICTICIAS SA DE CV", "", "", "GFI210101AA1", "0123450001")])
    return [("pf.xlsx", pf), ("pm.xlsx", pm), ("2026-08-prospector.csv", prospector),
            ("2026-08-informe.csv", informe), ("2026-08-pm.csv", pm_lay)]


def _conc(archivos):
    ins = clasificar_archivos(archivos)
    reqs = [q for r in ins.reportes for q in r.requeridas]
    return ins, conciliar(reqs, ins.layouts, CLAVES)


def test_deteccion_de_producto():
    assert producto_de_transaccion("11111111-aaaa-4bbb-8ccc-d") == "prospector_pf"
    assert producto_de_transaccion("0123456789abcdef012345678") == "informe_pf"
    assert producto_de_transaccion("0000000042") == "pm"
    assert producto_de_transaccion("hola") is None


def test_lectura(escenario):
    ins = clasificar_archivos(escenario)
    assert not ins.errores
    assert {r.entidad for r in ins.reportes} == {"PF", "PM"}
    assert sorted((l.producto, l.mes) for l in ins.layouts) == [
        ("informe_pf", "2026-08"), ("pm", "2026-08"), ("prospector_pf", "2026-08")]
    pros = next(l for l in ins.layouts if l.producto == "prospector_pf")
    assert any("sin 'No. transaccion'" in a for a in pros.avisos)


def test_clasificacion(escenario):
    _, conc = _conc(escenario)
    estados = {r.requerida.folio: r.estado for l in conc.lotes for r in l.resultados}
    assert estados == {"1": CRUZADA, "2": PROBABLE, "3": NO_ENCONTRADA, "4": CRUZADA, "5": SIN_LAYOUT, "123450001": CRUZADA}
    assert ("prospector_pf", "2023-10", 1) in conc.faltantes
    lotes = {l.id: l for l in conc.lotes}
    assert lotes["2026-08_FF00000003_prospector_pf"].estado == LOTE_LISTO
    assert lotes["2026-08_CM00000001_pm"].estado == LOTE_LISTO


def test_mismo_id_con_otra_fecha_es_probable(escenario):
    d = dict(escenario)
    d["pm.xlsx"] = xlsx_pm([("123450001", "GRUAS FICTICIAS SA DE CV", datetime(2024, 10, 11), "GFI210101AA1")])
    _, conc = _conc(list(d.items()))
    r = next(l for l in conc.lotes if l.entidad == "PM").resultados[0]
    assert r.estado == PROBABLE and "Mismo ID" in r.nota


def test_pm_ignora_ceros_a_la_izquierda(escenario):
    _, conc = _conc(escenario)
    pm = next(l for l in conc.lotes if l.entidad == "PM")
    assert pm.resultados[0].estado == CRUZADA


def test_probables_fuera_por_defecto(escenario):
    _, conc = _conc(escenario)
    lote = next(l for l in conc.lotes if l.id == "2026-08_FF00000003_prospector_pf")
    assert [f[1] for _, f in lote.filas_paquete()] == ["11111111-aaaa-4bbb-8ccc-d"]
    assert len(lote.filas_paquete(incluir_probables=True)) == 2


def test_paquetes(escenario, tmp_path):
    ins, conc = _conc(escenario)
    cfg = config_mod.cargar(CONFIG_PRUEBA)
    cfg["claves"] = CLAVES
    cfg["empresa"]["nombre"] = "Empresa Prueba SA"
    cfg["firmantes"] = {"rep": {"nombre": "Persona Facultada", "puesto": "Representante Legal", "firma": None},
                        "dir": {"nombre": "Otra Persona", "puesto": "Director", "firma": None}}
    cfg["carta"]["firmante"], cfg["carta"]["vobo"] = "rep", "dir"
    paquetes = generar_todo(conc, ins, cfg, tmp_path / "salida", fecha_carta=date(2026, 10, 19))
    ids = sorted(p.lote.id for p in paquetes)
    assert ids == ["2026-08_CM00000001_pm", "2026-08_FF00000001_informe_pf", "2026-08_FF00000003_prospector_pf"]

    carpeta = tmp_path / "salida" / "2026-08_FF00000003_prospector_pf"
    csv_salida = (carpeta / "layout_2026-08_FF00000003_prospector_pf.csv").read_bytes()
    original = dict(escenario)["2026-08-prospector.csv"]
    assert csv_salida.startswith(b"\xef\xbb\xbf")
    lineas = csv_salida.decode("utf-8-sig").splitlines()
    assert lineas[0] == ENC_LAYOUT and len(lineas) == 2
    assert lineas[1] in original.decode("utf-8-sig").splitlines()
    assert (carpeta / "excepciones_2026-08_FF00000003_prospector_pf.xlsx").exists()
    assert (carpeta / "carta_nip_2026-08_FF00000003_prospector_pf.pdf").stat().st_size > 1000

    doc = Document(str(carpeta / "carta_nip_2026-08_FF00000003_prospector_pf.docx"))
    texto = "\n".join(p.text for p in doc.paragraphs)
    celdas = "\n".join(c.text for c in doc.tables[0].rows[0].cells)
    assert "al 19 de octubre de 2026" in texto
    assert "Total de consultas son (1) del periodo 01-08-2026 al 31-08-2026" in texto
    assert "ANA PEREZ LOPEZ" in texto
    assert "Persona Facultada" in celdas and "Representante Legal" in celdas and "Otra Persona" in celdas
    assert "Empresa Prueba SA" in celdas
    assert doc.sections[0].header.paragraphs[0].runs  # logo en el membrete

    assert (tmp_path / "salida" / "cobertura.xlsx").exists()
    assert "bbbbbbbb-0000-0000-0000-0" in (tmp_path / "salida" / "no_encontradas_para_metabase.txt").read_text()


def test_parciales(escenario, tmp_path):
    escenario = [a for a in escenario if a[0] != "2026-08-informe.csv"]
    ins, conc = _conc(escenario)
    # Sin layout de informe, el lote de informe queda SIN_LAYOUT y el de prospector sigue LISTO
    lotes = {l.id: l.estado for l in conc.lotes}
    assert lotes["2026-08_FF00000001_informe_pf"] == SIN_LAYOUT
    assert LOTE_PARCIAL not in lotes.values()


def test_archivo_invalido():
    with pytest.raises(ErrorInsumo):
        leer_layout(b"a,b,c\n1,2,3\n", "x.csv")
    wb = openpyxl.Workbook()
    b = io.BytesIO()
    wb.save(b)
    with pytest.raises(ErrorInsumo):
        leer_pendientes(b.getvalue(), "vacio.xlsx")


def test_biblioteca_acumula_y_separa(escenario, tmp_path):
    from bdc.biblioteca import Biblioteca

    bib = Biblioteca(tmp_path / "insumos")
    d = dict(escenario)
    assert bib.agregar_layout("a.csv", d["2026-08-prospector.csv"]).ok
    r = bib.agregar_layout("copia.csv", d["2026-08-prospector.csv"])
    assert r.ok and "Ya estaba cargado" in r.mensaje
    assert bib.agregar_layout("pm.csv", d["2026-08-pm.csv"]).ok
    assert not bib.agregar_layout("basura.csv", b"x,y\n1,2\n").ok
    assert sorted(p.parent.name for p in bib.archivos_layout()) == ["pm", "prospector_pf"]

    r, rep = bib.agregar_reporte("pf.xlsx", d["pf.xlsx"])
    assert r.ok and rep.entidad == "PF"
    r, _ = bib.agregar_reporte("pf_nuevo.xlsx", xlsx_pf([("9", "FF00000003", "X", "y", datetime(2026, 9, 1), "Z")]))
    assert r.ok
    assert len(list((bib.buro / "anteriores").glob("PF_*.xlsx"))) == 1
    assert bib.nombre_original(bib.reportes()[0]) == "pf_nuevo.xlsx"


def test_bitacora(escenario, tmp_path):
    from bdc.bitacora import Bitacora, llaves_del_paquete

    _, conc = _conc(escenario)
    lote = next(l for l in conc.lotes if l.id == "2026-08_FF00000003_prospector_pf")
    bit = Bitacora(tmp_path / "bitacora.sqlite")
    ks = llaves_del_paquete(lote)
    assert ks == [("PF", "FF00000003", "11111111-aaaa-4bbb-8ccc-d")]
    assert len(llaves_del_paquete(lote, incluir_probables=True)) == 2
    eid = bit.marcar_enviado(lote, ks, nota="correo PF")
    assert set(bit.enviadas()) == set(ks)
    e = bit.envios()[0]
    assert (e.lote_id, e.consultas, e.nota) == (lote.id, 1, "correo PF")
    assert bit.llaves_por_envio()[eid] == set(ks)
    bit.deshacer(eid)
    assert bit.enviadas() == {} and bit.envios() == []


def test_correo_y_zip_para_enviar(escenario, tmp_path):
    from bdc import correo
    from bdc.paquetes import paquete_en_memoria

    _, conc = _conc(escenario)
    lote = next(l for l in conc.lotes if l.id == "2026-08_FF00000001_informe_pf")
    cfg = config_mod.cargar(CONFIG_PRUEBA)
    archivos = paquete_en_memoria(lote, cfg, fecha_carta=date(2026, 10, 19))
    assert any(n.endswith(".docx") for n in archivos)
    envio = correo.archivos_para_enviar(archivos)
    assert sorted(n.rsplit(".", 1)[1] for n in envio) == ["csv", "pdf"]

    msg = correo.armar_correo(lote, cfg, envio)
    assert msg["To"] == "analista.pf@ejemplo.com"
    assert msg["Subject"] == "Autorizaciones de BdC Empresa Ficticia SA de CV - persona física (Informe Buró) - 08-2026"
    cuerpo = msg.get_body(("plain",)).get_content()
    assert "Hola Ana" in cuerpo and "agosto del 2026" in cuerpo
    assert sorted(a.get_filename() for a in msg.iter_attachments()) == sorted(envio)


def test_layout_formato_viejo_con_reference():
    viejo = ("reference,No.,No. transacción,Fecha DE AUTORIZACION,Nombre (s),Paterno,Materno,RFC,Calle - No.,Colonia,"
             "Ciudad,Edo.,Ingreso nuevamente de NIP,Respuesta a leyenda de autorizacion,Cuenta,No. folio de consulta BC\n"
             "ffffffff-0000-0000-0000-5,999001,,31/01/2024,PERSONA ,FICTICIA,PRUEBA,FIPP931211AA1,CALLE 1,CENTRO,"
             "CIUDAD,EDO,S,S,,\n").encode("utf-8")
    lay = leer_layout(viejo, "2024-01-moffin-prospector_pf-layout.csv")
    assert lay.producto == "prospector_pf" and lay.mes == "2024-01"
    assert lay.encabezado[0] == "No." and len(lay.encabezado) == 15
    assert lay.filas[0][1] == "ffffffff-0000-0000-0000-5" and lay.filas[0][0] == "999001"


def test_pf_exige_misma_fecha_pm_acepta_un_dia(escenario):
    d = dict(escenario)
    d["2026-08-informe.csv"] = csv_layout([fila(20, "0123456789abcdef012345678", "14/08/2026", "EVA", "SOTO", "MORA", "SOME910101XX1", "9000000001")])
    d["2026-08-pm.csv"] = csv_layout([fila(30, "0123450001", "14/08/2026", "GRUAS FICTICIAS SA DE CV", "", "", "GFI210101AA1", "0123450001")])
    _, conc = _conc(list(d.items()))
    estados = {r.requerida.folio: (r.estado, r.nota) for l in conc.lotes for r in l.resultados}
    assert estados["4"][0] == PROBABLE and "rechaza" in estados["4"][1]
    assert estados["123450001"][0] == CRUZADA


def xlsx_consultas_pf(filas):
    """Formato 'Reporte de Consultas' de BCNET: IDs como número y otros encabezados."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Reporte de Consultas de Personas Físicas"])
    ws.append([])
    ws.append(["Fecha de Generación:", "31/10/2026", "Generado por:", "", "Total de resultados:", str(len(filas) + 1)])
    ws.append(["Id Consulta", "Id Línea", "Institución", "Nombre", "Fecha Consulta", "Tipo Producto", "Status",
               "Días Trans.", "Referencia", "R.F.C.", "Usuario"])
    for folio, clave, nombre, ref, fecha, rfc in filas:
        ws.append([float(folio), clave, "EMPRESA", nombre, fecha, "PRO", "PENDIENTE", 30.0, ref, rfc, "USUARIO"])
    ws.append(["", "", "", "", "", "", "", "", "", "", "Consultas por día:1"])
    ws.append(["", "", "", "", "", "", "", "", "", "", f"Total de consultas encontradas:{len(filas)}"])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def test_reporte_de_consultas_solo_reemplaza_su_periodo():
    from bdc.lectores import combinar_reportes

    listado = leer_pendientes(xlsx_pf([
        ("1", "FF00000003", "VIEJA PENDIENTE ", "aaaaaaaa-0000-0000-0000-0", datetime(2024, 5, 1), "VIPE1"),
        ("2", "FF00000003", "OCTUBRE YA NO ", "bbbbbbbb-0000-0000-0000-0", datetime(2026, 10, 5), "OCYN1"),
    ]), "listado.xlsx")
    consultas = leer_pendientes(xlsx_consultas_pf([
        ("9900000001", "FF00000003", "OCTUBRE SIGUE ", "cccccccc-0000-0000-0000-0", datetime(2026, 10, 1), "OCSI1"),
        ("9900000002", "FF00000003", "OCTUBRE SIGUE2 ", "dddddddd-0000-0000-0000-0", datetime(2026, 10, 31), "OCSI2"),
    ]), "consultas.xlsx")
    assert (consultas.entidad, consultas.alcance, consultas.total_declarado, consultas.avisos) == ("PF", "consultas", 2, [])
    assert consultas.requeridas[0].folio == "9900000001" and consultas.requeridas[0].clave == "FF00000003"
    vigentes = {q.folio for q in combinar_reportes([listado, consultas])}
    assert vigentes == {"1", "9900000001", "9900000002"}  # la de 2024 sigue; la de octubre que no viene, sale
