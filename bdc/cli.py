"""CLI: python -m bdc {cobertura|conciliar|circulo} ..."""
from __future__ import annotations

import argparse
import sys
import time
from datetime import date
from pathlib import Path

from . import config as config_mod
from .cruce import ESTADOS, conciliar
from .lectores import Insumos, clasificar_archivos, expandir_rutas
from .paquetes import generar_todo


def _cargar(args) -> Insumos:
    t = time.time()
    archivos = expandir_rutas(list(args.pendientes) + list(args.layouts))
    ins = clasificar_archivos(archivos)
    for e in ins.errores:
        print(f"! {e}", file=sys.stderr)
    for r in ins.reportes:
        print(f"Reporte {r.entidad}: {r.nombre_archivo} — {len(r.requeridas):,} requeridas (generado {r.fecha_generacion})")
        for a in r.avisos:
            print(f"  ! {a}")
    for l in sorted(ins.layouts, key=lambda l: (l.mes, l.producto)):
        print(f"Layout {l.producto:<14} {l.mes}: {l.nombre_archivo} — {len(l.filas):,} filas")
        for a in l.avisos:
            print(f"  ! {a}")
    print(f"(lectura: {time.time() - t:.1f}s)")
    if not ins.reportes:
        sys.exit("No se cargó ningún reporte de pendientes de Buró.")
    return ins


def _conciliar(ins: Insumos, cfg: dict):
    reqs = [q for r in ins.reportes for q in r.requeridas]
    return conciliar(reqs, ins.layouts, cfg["claves"], **cfg.get("cruce", {}))


def _imprimir_cobertura(conc) -> None:
    print()
    print(f"{'Mes':<8} {'Clave':<11} {'Producto':<14} {'Estado':<11} {'Req.':>7} " + " ".join(f"{e[:10]:>10}" for e in ESTADOS))
    for l in conc.lotes:
        c = l.conteo()
        print(f"{l.mes:<8} {l.clave:<11} {(l.producto or '?'):<14} {l.estado:<11} {len(l.resultados):>7} " + " ".join(f"{c[e]:>10}" for e in ESTADOS))
    t = conc.totales()
    print("\nTotales: " + " · ".join(f"{e} {t[e]:,}" for e in ESTADOS))
    if conc.claves_desconocidas:
        print("! Claves sin producto en config.yaml: " + ", ".join(conc.claves_desconocidas))
    if conc.faltantes:
        print(f"\nLayouts faltantes ({len(conc.faltantes)}): descárgalos de Moffin y vuelve a correr")
        for p, m, n in conc.faltantes:
            print(f"  {m}  {p:<24} {n:>7,} requeridas")


def _circulo(args) -> None:
    from . import circulo

    rep = circulo.leer_pendientes_cdc(args.pendientes)
    ev = circulo.leer_evidencia_cdc(args.evidencia)
    ent = circulo.armar(rep, ev, tipo=args.tipo, excluir=args.excluir,
                        completar_confirmaciones=args.completar_confirmaciones)
    print(f"Círculo, otorgante {rep.otorgante or '?'}: {len(rep.pendientes)} pendientes de auditar "
          f"(reporte del {rep.fecha_generacion or '?'})")
    print(f"  En layout NIP:   {len(ent.filas)}")
    print(f"  Sin evidencia:   {len(ent.sin_evidencia)}")
    print(f"  Excluidas:       {len(ent.excluidas)}")
    for a in ent.avisos:
        print(f"  ! {a}")
    motivos: dict = {}
    for s in ent.sin_evidencia:
        motivos[s.motivo] = motivos.get(s.motivo, 0) + 1
    for m, n in sorted(motivos.items(), key=lambda x: -x[1]):
        print(f"    {n:>4}  {m}")
    for k, ruta in circulo.generar(ent, args.salida, entrega_dia=args.entrega).items():
        print(f"{k}: {ruta}")


def main(argv=None) -> None:
    ap = argparse.ArgumentParser(prog="bdc", description="Conciliador de autorizaciones de Buró de Crédito y Círculo de Crédito")
    sub = ap.add_subparsers(dest="cmd", required=True)
    for nombre, ayuda in (("cobertura", "Muestra qué lotes están listos y qué layouts faltan"),
                          ("conciliar", "Genera los paquetes (layout + carta NIP) por lote")):
        p = sub.add_parser(nombre, help=ayuda)
        p.add_argument("--pendientes", "-p", nargs="+", required=True, help="Reporte(s) de pendientes de BCNET (.xlsx)")
        p.add_argument("--layouts", "-l", nargs="*", default=[], help="Layouts de Moffin: archivos .csv, carpetas o .zip")
        p.add_argument("--config", "-c", type=Path, default=None, help="Ruta a config.yaml")
    p = sub.choices["conciliar"]
    p.add_argument("--salida", "-o", type=Path, default=config_mod.RAIZ / "salida" / date.today().isoformat())
    p.add_argument("--incluir-parciales", action="store_true", help="Generar también lotes con requeridas sin layout")
    p.add_argument("--incluir-probables", action="store_true", help="Meter al layout los cruces PROBABLES (RFC+fecha+nombre)")
    p.add_argument("--sin-pdf", action="store_true", help="Solo Word, sin PDF")
    p.add_argument("--firmante", help="Perfil de firmante (Atentamente)")
    p.add_argument("--vobo", help="Perfil de firmante (Vo.Bo.)")
    p.add_argument("--lote", action="append", help="Generar solo este lote (id, p. ej. 2026-08_FF00000003_prospector_pf)")
    c = sub.add_parser("circulo", help="Círculo de Crédito: arma el layout NIP de las firmas pendientes de auditar")
    c.add_argument("--pendientes", "-p", required=True, type=Path,
                   help="Reporte 'Firmas pendientes de auditar' del portal Autoservicio 360 (.xlsx)")
    c.add_argument("--evidencia", "-e", required=True, type=Path,
                   help="Evidencia de Moffin con las columnas del layout de Círculo (.csv o .xlsx)")
    c.add_argument("--salida", "-o", type=Path, default=config_mod.RAIZ / "salida" / f"circulo_{date.today().isoformat()}")
    c.add_argument("--tipo", choices=("PF", "PM"), default="PF")
    c.add_argument("--entrega", type=int, default=1, help="Número de entrega del día (01, 02, …)")
    c.add_argument("--excluir", nargs="*", default=[], help="Folios CDC que se reportan por otro medio")
    c.add_argument("--completar-confirmaciones", action="store_true",
                   help="Poner SI en confirmaciones vacías de filas autorizadas en Moffin (solo si la empresa lo confirma)")
    args = ap.parse_args(argv)

    if args.cmd == "circulo":
        _circulo(args)
        return

    cfg = config_mod.cargar(args.config)
    ins = _cargar(args)
    conc = _conciliar(ins, cfg)
    _imprimir_cobertura(conc)

    if args.cmd == "conciliar":
        t = time.time()
        paquetes = generar_todo(
            conc, ins, cfg, args.salida,
            incluir_parciales=args.incluir_parciales, incluir_probables=args.incluir_probables,
            pdf=not args.sin_pdf, firmante=args.firmante, vobo=args.vobo, lotes=args.lote,
            progreso=lambda i, n, lid: print(f"  [{i + 1}/{n}] {lid}", flush=True),
        )
        print(f"\n{len(paquetes)} paquetes en {args.salida} ({time.time() - t:.1f}s)")


if __name__ == "__main__":
    main()
