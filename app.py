"""UI local (Streamlit) del conciliador de autorizaciones de Buró.

Correr con:  .venv/bin/streamlit run app.py
Todo se procesa en esta computadora; nada se sube a internet.
Los archivos subidos se guardan en insumos/ (gitignored) y se acumulan entre sesiones.

Una sola pantalla: se cargan las solicitudes de Buró y los layouts de Moffin, se arma un consolidado por
producto con todo lo pendiente, y un calendario muestra mes por mes qué pide Buró, qué está listo, qué
está en revisión y qué ya quedó reportado (Buró dejó de pedirlo en el reporte más nuevo).
"""
from __future__ import annotations

import html
import json
import re
from datetime import date, datetime
from pathlib import Path

import streamlit as st

from bdc import config as config_mod
from bdc import consolidado as cons_mod
from bdc import no_comprobada
from bdc import correo
from bdc import preparacion
from bdc.biblioteca import Biblioteca, leer_layout_guardado, leer_reporte_guardado
from bdc.bitacora import Bitacora
from bdc.carta import MESES
from bdc.lectores import PRODUCTOS, ErrorInsumo, combinar_reportes, expandir_rutas, sha256
from bdc.paquetes import COLUMNAS_EXCEPCION, _fila_excepcion, zip_archivos
from bdc.cruce import NO_ENCONTRADA, PROBABLE, SIN_LAYOUT, conciliar
from bdc.resumen import resumen, totales

st.set_page_config(page_title="Autorizaciones Buró", page_icon="📄", layout="wide")

ss = st.session_state
ss.setdefault("cfg", config_mod.cargar())
ss.setdefault("k_buro", 0)
ss.setdefault("k_lay", 0)
ss.setdefault("mensajes", [])
ss.setdefault("descargas", {})
bib = Biblioteca()
bit = Bitacora()
cfg = ss.cfg


# ------------------------------------------------------------------ lectura con caché
def _firma(p: Path):
    s = p.stat()
    return (str(p), s.st_mtime_ns, s.st_size)


@st.cache_resource(show_spinner=False, max_entries=8)
def _reporte(firma):
    return leer_reporte_guardado(Path(firma[0]))


@st.cache_resource(show_spinner=False, max_entries=500)
def _layout(firma):
    return leer_layout_guardado(Path(firma[0]))


@st.cache_resource(show_spinner=False, max_entries=4)
def _conciliar(firmas_rep, firmas_lay, claves_json, cruce_json):
    reps = [_reporte(f) for f in firmas_rep]
    lays = [_layout(f) for f in firmas_lay]
    reqs = combinar_reportes(reps)
    return reps, lays, conciliar(reqs, lays, json.loads(claves_json), **json.loads(cruce_json))


@st.cache_resource(show_spinner=False, max_entries=32)
def _registrar_historial(firma):
    """Guarda en la bitácora qué pedía cada reporte de Buró (vigente o anterior). Una vez por archivo.

    Si el archivo ya está en el historial no se vuelve a leer: los reportes PF pesan ~20 MB y tardan ~15 s cada uno.
    """
    if bit.reporte_registrado(sha256(Path(firma[0]).read_bytes())):
        return True
    bit.registrar_reporte(_reporte(firma), datetime.fromtimestamp(firma[1] / 1e9))
    return True


def estado_actual():
    anteriores = sorted((bib.buro / "anteriores").glob("*.xlsx")) if (bib.buro / "anteriores").exists() else []
    for p in anteriores + bib.reportes():
        _registrar_historial(_firma(p))
    rep_files = [_firma(p) for p in bib.reportes()]
    lay_files = [_firma(p) for p in bib.archivos_layout()]
    if not rep_files:
        return [], [_layout(f) for f in lay_files], None
    with st.spinner("Conciliando… (la primera lectura del reporte PF de 200k filas tarda ~15 s)"):
        return _conciliar(tuple(rep_files), tuple(lay_files),
                          json.dumps(cfg["claves"], sort_keys=True), json.dumps(cfg.get("cruce", {}), sort_keys=True))


def _mostrar_mensajes():
    for ok, texto in ss.mensajes:
        (st.success if ok else st.error)(texto)
    ss.mensajes = []


# ------------------------------------------------------------------ barra lateral
with st.sidebar:
    vista = st.radio("Vista", ["Conciliación", "⚙️ Configuración"], label_visibility="collapsed")
    st.divider()
    st.header("Opciones de la carta")
    perfiles = list(cfg["firmantes"].keys())
    etiqueta = lambda k: f"{cfg['firmantes'][k].get('nombre')} — {cfg['firmantes'][k].get('puesto')}"  # noqa: E731
    idx = lambda k: perfiles.index(k) if k in perfiles else 0  # noqa: E731
    firmante = st.selectbox("Atentamente (persona facultada)", perfiles, format_func=etiqueta, index=idx(cfg["carta"]["firmante"]))
    vobo = st.selectbox("Vo.Bo.", perfiles, format_func=etiqueta, index=idx(cfg["carta"]["vobo"]))
    fecha_carta = st.date_input("Fecha de la carta", value=date.today(), format="DD/MM/YYYY")
    probables_pf = st.checkbox(
        "Incluir probables de persona física",
        value=bool((cfg.get("consolidado") or {}).get("probables_pf", True)),
        help="Van con los datos de la consulta de Buró (referencia, fecha y folio) y el resto del registro de Moffin, "
             "como indicó Buró PF. En persona moral los probables siempre van, con el folio de Buró (así lo pidió Buró PM).",
    )
    pdf = st.checkbox("Incluir PDF", value=True)

clave_opciones = json.dumps({"p": probables_pf, "pdf": pdf, "f": str(fecha_carta), "fi": firmante, "v": vobo,
                             "cfg": {k: v for k, v in cfg.items() if not k.startswith("_")}}, sort_keys=True, default=str)


# ================================================================== Conciliación
def _cargar_buro():
    subidos = st.file_uploader("Reportes de BCNET (.xlsx), PF y/o PM", type=["xlsx"],
                               accept_multiple_files=True, key=f"buro_{ss.k_buro}")
    st.caption("Acepta el Listado de conciliación (todo lo pendiente: reemplaza al anterior) y el Reporte de Consultas "
               "(un periodo: solo reemplaza esas fechas). Lo que ya no venga se marca como reportado.")
    if subidos:
        with st.spinner("Leyendo reporte(s)…"):
            for f in subidos:
                r, _ = bib.agregar_reporte(f.name, f.getvalue())
                ss.mensajes.append((r.ok, f"{f.name}: {r.mensaje}"))
        ss.k_buro += 1
        ss.descargas = {}
        st.rerun()


def _cargar_layouts():
    subidos = st.file_uploader("Layouts mensuales de Moffin (.csv / .zip)", type=["csv", "zip"],
                               accept_multiple_files=True, key=f"lay_{ss.k_lay}")
    ruta = st.text_input("…o una carpeta de esta computadora (p. ej. ~/Downloads)", key="ruta_lay")
    patron = st.text_input("Solo archivos que contengan", value="moffin")
    if st.button("Cargar carpeta", disabled=not ruta):
        try:
            archivos = [(n, d) for n, d in expandir_rutas([Path(ruta).expanduser()])
                        if n.lower().endswith((".csv", ".zip")) and patron.lower() in n.lower()]
        except ErrorInsumo as e:
            archivos = []
            ss.mensajes.append((False, str(e)))
        for n, d in archivos:
            r = bib.agregar_layout(n, d)
            ss.mensajes.append((r.ok, f"{n}: {r.mensaje}"))
        if not archivos:
            ss.mensajes.append((False, "No encontré layouts en esa carpeta."))
        ss.descargas = {}
        st.rerun()
    if subidos:
        for f in subidos:
            r = bib.agregar_layout(f.name, f.getvalue())
            ss.mensajes.append((r.ok, f"{f.name}: {r.mensaje}"))
        ss.k_lay += 1
        ss.descargas = {}
        st.rerun()


def _archivos_cargados(reportes, layouts):
    st.markdown("**Solicitudes de Buró**")
    if not reportes:
        st.caption("Ninguna.")
    for ruta, rep in zip(bib.reportes(), reportes):
        a, b = st.columns([5, 1])
        tipo = "listado completo" if rep.alcance == "listado" else "consultas " + " a ".join(dict.fromkeys([rep.meses[0], rep.meses[-1]]))
        a.markdown(f"{'Personas Físicas' if rep.entidad == 'PF' else 'Personas Morales'} · {tipo} · **{len(rep.requeridas):,}** "
                   f"pendientes · generado {rep.fecha_generacion or '—'}  \n<small>{rep.nombre_archivo}</small>",
                   unsafe_allow_html=True)
        if b.button("✕", key=f"del_rep_{ruta.name}", help="Quitar este reporte"):
            bib.eliminar(ruta)
            st.rerun()
    st.markdown("**Layouts de Moffin**")
    for prod in PRODUCTOS:
        meses = sorted({l.mes for l in layouts if l.producto == prod})
        st.caption(f"{PRODUCTOS[prod][1]} ({len(meses)}): " + (f"{meses[0]} a {meses[-1]}" if meses else "ninguno"))


def _tarjeta_consolidado(cons, borrador):
    prod = cons.producto
    st.markdown(f"#### {PRODUCTOS[prod][1]}")
    if not cons.total:
        st.success("Nada por mandar.")
        return
    ini, fin = cons.periodo
    st.markdown(f"**{cons.total:,}** consultas · {len(cons.meses)} meses  \n"
                f"{ini:%d/%m/%Y} al {fin:%d/%m/%Y}" + (f"  \n{len(cons.ajustes):,} con folio de Buró" if cons.ajustes else ""))
    k = (prod, clave_opciones, cons.total, cons.folios[0], cons.folios[-1])
    archivos = ss.descargas.get(k)
    if archivos is None:
        if st.button("Preparar consolidado", key=f"prep_{prod}", type="primary", disabled=bool(_config_pendiente()),
                     help="Completa primero ⚙️ Configuración" if _config_pendiente() else None):
            with st.spinner("Generando layout y carta…"):
                ss.descargas[k] = cons_mod.generar(cons, cfg, pdf=pdf, fecha=fecha_carta, firmante=firmante, vobo=vobo)
            st.rerun()
        return
    mails = cons_mod.correos(archivos)
    envio = {n: d for m in mails for n, d in m.items()}
    st.download_button("⬇️ ZIP para enviar", zip_archivos(envio), file_name=f"consolidado_{cons.nombre}_{date.today()}.zip",
                       mime="application/zip", key=f"zip_{prod}", type="primary", width="stretch",
                       help="Carta PDF firmada + layout comprimido" + (f" en {len(mails)} partes" if len(mails) > 1 else ""))
    c = st.columns(3)
    for col, (ext, et) in zip(c, ((".pdf", "PDF"), (".docx", "Word"), (".xlsx", "Control"))):
        n = next((x for x in archivos if x.endswith(ext)), None)
        if n:
            col.download_button(et, archivos[n], file_name=n, key=f"dl{ext}_{prod}", width="stretch")
    if len(mails) > 1:
        st.caption(f"El layout va partido en {len(mails)} correos para que no rebote.")
    if borrador:
        st.markdown(f"📝 [Borrador en Gmail]({borrador[1]}) del {borrador[0][:10]}")
    elif st.button(f"📝 Crear {'borrador' if len(mails) == 1 else f'{len(mails)} borradores'} en Gmail", key=f"draft_{prod}",
                   disabled=not correo.configurado(), help=None if correo.configurado() else "Conecta Gmail en ⚙️ Configuración"):
        with st.spinner("Creando borrador(es) en Gmail…"):
            try:
                for i, adj in enumerate(mails, 1):
                    d = correo.crear_borrador(correo.armar_correo_consolidado(cons, cfg, adj, i, len(mails)))
                    bit.registrar_borrador(f"consolidado_{prod}", d["id"], d["url"], cons.total)
                ss.mensajes.append((True, f"{PRODUCTOS[prod][1]}: borrador(es) creados en Gmail."))
            except Exception as e:  # noqa: BLE001 — se muestra al usuario
                ss.mensajes.append((False, f"{PRODUCTOS[prod][1]}: no se pudo crear el borrador ({e})"))
        st.rerun()
    with st.popover("✓ Ya lo mandé", width="stretch"):
        st.caption("Las pasa a «en revisión» para que no se vuelvan a mandar. Cuando subas el siguiente reporte de Buró, "
                   "las que ya no pida quedan como reportadas.")
        ok = st.checkbox("Confirmo que ya lo envié a Buró", key=f"conf_{prod}")
        if st.button("Marcar como enviado", disabled=not ok, key=f"marcar_{prod}"):
            cons_mod.marcar_enviado(bit, cons, nota=f"Consolidado {PRODUCTOS[prod][1]}")
            ss.descargas = {}
            st.rerun()


COLORES = {  # fondo, texto
    "reportada": ("#d8f3dc", "#1b4332"),
    "en_revision": ("#dbeafe", "#1e3a8a"),
    "lista": ("#fde68a", "#78350f"),
    "sin_layout": ("#e5e7eb", "#374151"),
    "revisar": ("#fecaca", "#7f1d1d"),
}
ETIQUETAS = {
    "reportada": "Reportada (Buró ya no la pide)",
    "en_revision": "Enviada, en revisión de Buró",
    "lista": "Lista para mandar",
    "sin_layout": "Falta layout de Moffin",
    "revisar": "Por revisar (no encontrada / probable)",
}
MES_CORTO = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]


def _calendario(res, producto):
    meses = {m: c for (p, m), c in res.items() if p == producto and re.match(r"^\d{4}-\d{2}$", m)}
    if not meses:
        return "<p>Buró no pide nada de este producto.</p>"
    anios = range(min(int(m[:4]) for m in meses), max(int(m[:4]) for m in meses) + 1)
    filas = []
    for a in anios:
        celdas = [f"<th>{a}</th>"]
        for i in range(12):
            c = meses.get(f"{a}-{i + 1:02d}")
            if not c or not sum(c.values()):
                celdas.append("<td class='vacio'></td>")
                continue
            pendientes = {e: c[e] for e in ("en_revision", "revisar") if c[e]}
            if c["lista"]:
                dominante = "lista"
            elif c["sin_layout"]:
                dominante = "sin_layout"
            elif pendientes:
                dominante = max(pendientes, key=pendientes.get)
            else:
                dominante = "reportada"
            fondo, texto = COLORES[dominante]
            pend = sum(c.values()) - c["reportada"]
            principal = f"{pend:,}" if pend else "✓"
            detalle = " · ".join(f"{c[e]:,} {ETIQUETAS[e].split(' (')[0].lower()}" for e in ESTADOS_ORDEN if c[e])
            sub = []
            if c["lista"]:
                sub.append(f"{c['lista']:,} listas")
            if c["sin_layout"]:
                sub.append(f"{c['sin_layout']:,} sin layout")
            if c["revisar"]:
                sub.append(f"{c['revisar']:,} revisar")
            if c["en_revision"] and dominante == "en_revision" and not sub:
                sub.append("en revisión")
            if c["reportada"]:
                sub.append(f"{c['reportada']:,} reportadas")
            celdas.append(
                f"<td style='background:{fondo};color:{texto}' title='{html.escape(MESES[i].capitalize())} {a}: {html.escape(detalle)}'>"
                f"<b>{principal}</b><br><small>{html.escape(' · '.join(sub[:2]))}</small></td>"
            )
        filas.append("<tr>" + "".join(celdas) + "</tr>")
    leyenda = "".join(
        f"<span style='background:{COLORES[e][0]};color:{COLORES[e][1]}'>{ETIQUETAS[e]}</span>" for e in ESTADOS_ORDEN
    )
    return f"""
<style>
.cal {{border-collapse:separate;border-spacing:4px;width:100%;table-layout:fixed;font-family:sans-serif}}
.cal th {{font-size:12px;color:#6b7280;font-weight:600;padding:2px}}
.cal td {{border-radius:8px;padding:6px 4px;text-align:center;font-size:15px;line-height:1.15;height:46px}}
.cal td small {{font-size:10px;opacity:.85}}
.cal td.vacio {{background:transparent;border:1px dashed #e5e7eb}}
.ley span {{display:inline-block;border-radius:6px;padding:2px 8px;margin:2px 6px 2px 0;font-size:12px;font-family:sans-serif}}
</style>
<table class='cal'><tr><th></th>{''.join(f'<th>{m}</th>' for m in MES_CORTO)}</tr>{''.join(filas)}</table>
<div class='ley'>{leyenda}</div>
<p style='font-size:12px;color:#6b7280;font-family:sans-serif'>El número es lo que Buró todavía tiene pendiente ese mes; ✓ = ya no pide nada.
Pasa el mouse sobre un mes para ver el detalle.</p>"""


ESTADOS_ORDEN = ("lista", "en_revision", "sin_layout", "revisar", "reportada")


def _config_pendiente():
    return preparacion.bloqueantes(preparacion.revisar_config(cfg))


def vista_conciliacion():
    reportes, layouts, conc = estado_actual()
    st.title("Autorizaciones de Buró de Crédito")
    pendiente = _config_pendiente()
    if pendiente:
        st.warning("**Falta configurar** (⚙️ Configuración en la barra lateral) antes de generar cartas:\n\n"
                   + "\n".join(f"- {p.detalle} → {p.como}" for p in pendiente))
    b1, b2, b3, _ = st.columns([1.3, 1.3, 1.1, 2])
    with b1.popover("📥 Cargar solicitud de Buró", width="stretch"):
        _cargar_buro()
    with b2.popover("📥 Cargar layouts de Moffin", width="stretch"):
        _cargar_layouts()
    with b3.popover("📂 Archivos cargados", width="stretch"):
        _archivos_cargados(reportes, layouts)
    _mostrar_mensajes()

    if not conc:
        st.info("Carga primero la solicitud de Buró (Listado de conciliación de BCNET, estatus PENDIENTE).")
        return

    enviadas = set(bit.enviadas())
    consolidados = {p: cons_mod.armar(conc, p, enviadas, incluir_probables_pf=probables_pf) for p in PRODUCTOS}
    listas = {k for c in consolidados.values() for k in c.llaves()}
    vigentes = {(r.requerida.entidad, r.requerida.clave, r.requerida.llave) for l in conc.lotes for r in l.resultados}
    reportadas = {}
    for ent in ("PF", "PM"):
        reportadas.update(bit.reportadas(ent, vigentes))
    res = resumen(conc, listas, enviadas & vigentes, reportadas, cfg["claves"])
    t = totales(res)

    cols = st.columns(3) + st.columns(3)
    cols[0].metric("Pide Buró hoy", f"{len(vigentes):,}")
    cols[1].metric("Listas para mandar", f"{t['lista']:,}")
    cols[2].metric("En revisión de Buró", f"{t['en_revision']:,}", help="Ya las mandamos y Buró todavía no las quita del reporte.")
    cols[3].metric("Falta layout", f"{t['sin_layout']:,}")
    cols[4].metric("Por revisar", f"{t['revisar']:,}", help="No están en el layout del mes o son cruces probables que no se mandan.")
    cols[5].metric("Ya reportadas", f"{t['reportada']:,}", help="Buró las pedía antes (o las mandamos) y ya no vienen en el reporte vigente.")
    if conc.claves_desconocidas:
        st.warning("Claves sin producto en Configuración: " + ", ".join(conc.claves_desconocidas))

    st.subheader("Consolidado por mandar")
    st.caption("Un solo layout y una sola carta por producto con todo lo conciliado que no se ha mandado. La carta lista folios.")
    borradores = bit.borradores()
    for col, prod in zip(st.columns(3), PRODUCTOS):
        with col.container(border=True):
            _tarjeta_consolidado(consolidados[prod], borradores.get(f"consolidado_{prod}"))

    st.subheader("Calendario: lo que pide Buró contra lo entregado")
    for tab, prod in zip(st.tabs([PRODUCTOS[p][1] for p in PRODUCTOS]), PRODUCTOS):
        with tab:
            tp = totales(res, prod)
            st.caption(" · ".join(f"{tp[e]:,} {ETIQUETAS[e].split(' (')[0].lower()}" for e in ESTADOS_ORDEN))
            st.html(_calendario(res, prod))

    with st.expander(f"Detalle de lo que falta ({t['sin_layout'] + t['revisar']:,})"):
        st.markdown("**Carta responsiva de no comprobadas** (para las que no se encuentren en Moffin). "
                    "Revisa el motivo y las medidas en ⚙️ Configuración antes de mandarla.")
        for col, prod in zip(st.columns(3), PRODUCTOS):
            regs = no_comprobada.registros_no_encontradas(conc, prod, enviadas)
            if not regs:
                col.caption(f"{PRODUCTOS[prod][1]}: sin no encontradas.")
                continue
            k = ("no_comprobada", prod, clave_opciones, len(regs))
            if k not in ss.descargas and col.button(f"Preparar carta {PRODUCTOS[prod][1]} ({len(regs):,})", key=f"nc_{prod}"):
                import tempfile
                d = no_comprobada.datos_desde_config(cfg, PRODUCTOS[prod][0], regs, fecha=fecha_carta, firmante=firmante)
                with tempfile.TemporaryDirectory() as tmp:
                    ss.descargas[k] = (no_comprobada.generar_pdf(d, Path(tmp) / "c.pdf").read_bytes(),
                                       no_comprobada.generar_docx(d, Path(tmp) / "c.docx").read_bytes())
            if k in ss.descargas:
                pdf_b, docx_b = ss.descargas[k]
                nombre = f"responsiva_no_comprobada_{cons_mod.NOMBRE[prod]}"
                col.download_button(f"PDF {PRODUCTOS[prod][1]}", pdf_b, file_name=f"{nombre}.pdf", key=f"ncp_{prod}")
                col.download_button(f"Word {PRODUCTOS[prod][1]}", docx_b, file_name=f"{nombre}.docx", key=f"ncw_{prod}")
        if conc.faltantes:
            st.markdown("**Layouts que faltan descargar de Moffin**")
            st.dataframe([{"Mes": m, "Producto": p, "Requeridas sin layout": n} for p, m, n in conc.faltantes],
                         width="stretch", hide_index=True)
        st.markdown("**Consultas por revisar** (buscar en Metabase las no encontradas)")
        ver = st.multiselect("Estados", [PROBABLE, NO_ENCONTRADA, SIN_LAYOUT], default=[PROBABLE, NO_ENCONTRADA])
        filas = [dict(zip(COLUMNAS_EXCEPCION, _fila_excepcion(l, r))) for l in conc.lotes for r in l.resultados
                 if r.estado in ver and (r.requerida.entidad, r.requerida.clave, r.requerida.llave) not in listas]
        st.caption(f"{len(filas):,} registros" + (" (se muestran los primeros 5,000)" if len(filas) > 5000 else ""))
        st.dataframe(filas[:5000], width="stretch", hide_index=True)

    with st.expander("Envíos registrados"):
        envios = bit.envios()
        if not envios:
            st.caption("Todavía no hay envíos registrados.")
        por_envio = bit.llaves_por_envio()
        for e in envios[:200]:
            ks = por_envio.get(e.id, set())
            siguen = sum(k in vigentes for k in ks)
            a, b, c, d = st.columns([1.4, 3, 2, 0.8])
            a.write(e.enviado_en.strftime("%d/%m/%Y %H:%M"))
            b.write(f"{e.mes} · {PRODUCTOS.get(e.lote_id.split('_', 2)[-1], ('', e.lote_id))[1]} · {e.clave}"
                    + (f" · {e.nota}" if e.nota else ""))
            c.write(f"{e.consultas:,} enviadas · {len(ks) - siguen:,} reportadas")
            if d.button("Deshacer", key=f"undo_{e.id}", help="Quita este envío de la bitácora"):
                bit.deshacer(e.id)
                st.rerun()
        if len(envios) > 200:
            st.caption(f"Se muestran los 200 más recientes de {len(envios):,}.")


# ================================================================== Configuración
def _lienzo_firma(clave):
    """Recuadro para firmar con mouse o trackpad. Regresa la firma recortada (PNG transparente) o None."""
    from PIL import Image
    from streamlit_drawable_canvas import st_canvas

    lienzo = st_canvas(stroke_width=3, stroke_color="#0b1f5c", background_color="rgba(255,255,255,0)",
                       height=180, width=640, drawing_mode="freedraw", display_toolbar=True, key=f"lienzo_{clave}")
    st.caption("Firma dentro del recuadro. Con el ícono de bote de basura lo borras y vuelves a empezar.")
    if lienzo.image_data is None or not lienzo.json_data or not lienzo.json_data.get("objects"):
        return None
    img = Image.fromarray(lienzo.image_data.astype("uint8"), "RGBA")
    caja = img.getchannel("A").getbbox()
    if not caja:
        return None
    m = 6
    return img.crop((max(caja[0] - m, 0), max(caja[1] - m, 0), min(caja[2] + m, img.width), min(caja[3] + m, img.height)))


@st.dialog("Firma", width="large")
def _dialogo_firma(clave):
    trazo = _lienzo_firma(clave)
    if st.button("Guardar esta firma", type="primary", disabled=trazo is None):
        base = config_mod.RAIZ
        destino = base / "assets" / "firmas" / f"{clave}.png"
        destino.parent.mkdir(parents=True, exist_ok=True)
        trazo.save(destino)
        cfg["firmantes"][clave]["firma"] = str(destino.relative_to(base))
        config_mod.guardar(cfg)
        ss.descargas = {}
        st.rerun()


def vista_configuracion():
    base = config_mod.RAIZ
    st.title("⚙️ Configuración")
    st.markdown("Estos datos aparecen en la carta NIP y en los correos. Se guardan en `config.yaml`.")

    st.subheader("Empresa y membrete")
    c1, c2 = st.columns([2, 1])
    cfg["empresa"]["nombre"] = c1.text_input("Nombre de la empresa", cfg["empresa"].get("nombre", ""))
    cfg["empresa"]["ciudad"] = c1.text_input("Ciudad y estado de emisión", cfg["empresa"].get("ciudad", ""))
    logo_actual = config_mod.resolver_ruta(cfg, cfg["empresa"].get("logo"))
    if logo_actual:
        c2.image(str(logo_actual), caption="Logo actual (hoja membretada)", width=220)
    nuevo_logo = c2.file_uploader("Cambiar logo", type=["png", "jpg", "jpeg"], key="logo")
    if nuevo_logo:
        destino = base / "assets" / f"logo_{re.sub(r'[^A-Za-z0-9._-]', '_', nuevo_logo.name)}"
        destino.parent.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(nuevo_logo.getvalue())
        if cfg["empresa"].get("logo") != str(destino.relative_to(base)):
            cfg["empresa"]["logo"] = str(destino.relative_to(base))
            config_mod.guardar(cfg)
    if logo_actual and c2.button("Quitar logo"):
        cfg["empresa"]["logo"] = None

    st.subheader("Destinatario de la carta")
    c1, c2 = st.columns(2)
    txt = c1.text_area("Persona física y Prospector (una línea por renglón)", "\n".join(cfg.get("destinatario_pf") or []), height=110)
    cfg["destinatario_pf"] = [l.strip() for l in txt.splitlines() if l.strip()]
    txt = c2.text_area("Persona moral (una línea por renglón)", "\n".join(cfg.get("destinatario") or []), height=110)
    cfg["destinatario"] = [l.strip() for l in txt.splitlines() if l.strip()]

    st.subheader("Carta de autorizaciones no comprobadas")
    st.caption("Motivo y medidas son declaraciones de la empresa ante Buró: deben ser ciertos.")
    nc = cfg.setdefault("no_comprobada", {})
    c1, c2 = st.columns(2)
    for col, ent, et in ((c1, "pf", "Destinatario persona física"), (c2, "pm", "Destinatario persona moral (vacío = el de la carta NIP)")):
        txt = col.text_area(et, "\n".join(nc.get(f"destinatario_{ent}") or []), height=90, key=f"nc_dest_{ent}")
        nc[f"destinatario_{ent}"] = [l.strip() for l in txt.splitlines() if l.strip()]
    nc["motivo"] = st.text_area("Motivo (completa: «…no será entregado debido a que …»)", nc.get("motivo", ""), height=70)
    nc["medidas"] = st.text_area("Medidas para que no vuelva a suceder", nc.get("medidas", ""), height=90)

    st.subheader("Personas facultadas / firmantes")
    for clave in list(cfg["firmantes"].keys()):
        f = cfg["firmantes"][clave]
        with st.expander(f"{f.get('nombre') or clave} — {f.get('puesto', '')}", expanded=False):
            c1, c2 = st.columns([2, 1])
            f["nombre"] = c1.text_input("Nombre completo", f.get("nombre", ""), key=f"n_{clave}")
            f["puesto"] = c1.text_input("Puesto", f.get("puesto", ""), key=f"p_{clave}")
            firma = config_mod.resolver_ruta(cfg, f.get("firma"))
            if firma:
                c2.image(str(firma), caption="Firma", width=180)
            if c2.button("✍️ Firmar aquí", key=f"firmar_{clave}"):
                _dialogo_firma(clave)
            sub_f = c2.file_uploader("…o sube una imagen (PNG con fondo transparente)", type=["png", "jpg", "jpeg"], key=f"f_{clave}")
            if sub_f:
                destino = base / "assets" / "firmas" / f"{clave}{Path(sub_f.name).suffix.lower()}"
                destino.parent.mkdir(parents=True, exist_ok=True)
                destino.write_bytes(sub_f.getvalue())
                if f.get("firma") != str(destino.relative_to(base)):
                    f["firma"] = str(destino.relative_to(base))
                    config_mod.guardar(cfg)
                    ss.descargas = {}
            if firma and c2.button("Quitar firma", key=f"qf_{clave}"):
                f["firma"] = None
            if len(cfg["firmantes"]) > 1 and c1.button("Eliminar perfil", key=f"del_{clave}"):
                del cfg["firmantes"][clave]
                st.rerun()
    with st.form("nuevo_firmante", clear_on_submit=True):
        st.caption("Agregar perfil")
        c1, c2 = st.columns(2)
        n = c1.text_input("Nombre completo")
        p = c2.text_input("Puesto")
        if st.form_submit_button("Agregar") and n:
            k = re.sub(r"[^a-z0-9]+", "_", n.lower()).strip("_")[:30] or "firmante"
            cfg["firmantes"][k] = {"nombre": n, "puesto": p, "firma": None}
            st.rerun()

    perfiles_cfg = list(cfg["firmantes"].keys())
    c1, c2 = st.columns(2)
    cfg["carta"]["firmante"] = c1.selectbox("Firmante por defecto (Atentamente)", perfiles_cfg, index=idx(cfg["carta"]["firmante"]))
    cfg["carta"]["vobo"] = c2.selectbox("Vo.Bo. por defecto", perfiles_cfg, index=idx(cfg["carta"]["vobo"]))

    st.subheader("Correo a Buró (borradores en Gmail)")
    cc = cfg.setdefault("correo", {})
    if correo.conectado():
        c1, c2 = st.columns([3, 1])
        c1.success("Gmail conectado. Los borradores se crean en la cuenta que autorizaste.")
        if c2.button("Desconectar Gmail"):
            correo.desconectar()
            st.rerun()
    elif correo.configurado():
        st.info("Credenciales listas. La primera vez que crees un borrador se abrirá el navegador para autorizar a Gmail.")
    else:
        st.warning(
            "Gmail aún no está conectado. Pasos (una vez): en Google Cloud habilita la **Gmail API**, crea un "
            "**ID de cliente OAuth** tipo *App de escritorio*, descarga el JSON y súbelo aquí."
        )
        cred = st.file_uploader("Credenciales OAuth de Google (.json)", type=["json"], key="gmail_cred")
        if cred:
            correo.SECRETOS.mkdir(exist_ok=True)
            correo.CREDENCIALES.write_bytes(cred.getvalue())
            st.rerun()
    for ent, nombre in (("PF", "Personas Físicas (Trans Union)"), ("PM", "Personas Morales (Buró Empresas)")):
        d = cc.setdefault(ent, {"para": [], "cc": [], "saludo": ""})
        c1, c2, c3 = st.columns([2, 2, 1])
        d["para"] = [x.strip() for x in c1.text_input(f"Para — {nombre}", ", ".join(d.get("para", [])), key=f"para_{ent}").split(",") if x.strip()]
        d["cc"] = [x.strip() for x in c2.text_input("CC", ", ".join(d.get("cc", [])), key=f"cc_{ent}").split(",") if x.strip()]
        d["saludo"] = c3.text_input("Saludo", d.get("saludo", ""), key=f"saludo_{ent}")
    cc["asunto_consolidado"] = st.text_input("Asunto", cc.get("asunto_consolidado", ""), help="Campos: {empresa} {producto} {parte}")
    cc["cuerpo_consolidado"] = st.text_area(
        "Cuerpo", cc.get("cuerpo_consolidado", ""), height=170,
        help="Campos: {saludo} {empresa} {producto} {periodo} {consultas} {nota_parte} {firma}")
    cc["firma"] = st.text_input("Firma del correo", cc.get("firma", ""))
    cons_cfg = cfg.setdefault("consolidado", {})
    cons_cfg["max_mb_por_correo"] = st.number_input(
        "Tamaño máximo del layout por correo (MB)", min_value=1.0, max_value=8.0, step=0.5,
        value=float(cons_cfg.get("max_mb_por_correo", 4)),
        help="El servidor de Buró rebotó un correo de 11.8 MB. Si el layout pesa más, se parte en varios correos.")

    st.subheader("Claves de Buró → producto")
    claves = st.data_editor(
        [{"Clave": k, "Producto": v} for k, v in cfg["claves"].items()],
        num_rows="dynamic", width="stretch", hide_index=True,
        column_config={"Producto": st.column_config.SelectboxColumn(options=list(PRODUCTOS), required=True)},
    )
    cfg["claves"] = {r["Clave"].strip(): r["Producto"] for r in claves if r.get("Clave") and r.get("Producto")}

    if st.button("Guardar configuración", type="primary"):
        config_mod.guardar(cfg)
        ss.descargas = {}
        st.success("Guardado en config.yaml")


if vista == "Conciliación":
    vista_conciliacion()
else:
    vista_configuracion()
