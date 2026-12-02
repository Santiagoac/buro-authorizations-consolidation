"""Checklist antes de una auditoría: ¿está todo para conciliar y armar los paquetes?

    .venv/bin/python evals/preflight.py            # entorno + configuración + insumos (concilia para ver faltantes)
    .venv/bin/python evals/preflight.py --rapido   # sin conciliar (no lee los reportes grandes)
    .venv/bin/python evals/preflight.py --json     # para que Claude lo lea

Sale con código 1 si falta algo obligatorio. Cada punto dice qué pedirle a la persona.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bdc import config as config_mod  # noqa: E402
from bdc import preparacion as prep  # noqa: E402

GRUPOS = {"entorno": "Entorno", "configuracion": "Configuración", "insumos": "Insumos"}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--rapido", action="store_true", help="No conciliar (no calcula qué layouts faltan)")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)

    cfg = config_mod.cargar()
    puntos = prep.revisar_entorno() + prep.revisar_config(cfg) + prep.revisar_insumos(cfg=cfg, conciliar=not a.rapido)
    falta = prep.bloqueantes(puntos)

    if a.json:
        print(json.dumps({"listo": not falta, "puntos": [vars(p) for p in puntos]}, ensure_ascii=False, indent=2))
        return 1 if falta else 0

    grupo = None
    for p in puntos:
        if p.grupo != grupo:
            grupo = p.grupo
            print(f"\n{GRUPOS[grupo]}")
        print(f"  {p.icono} {p.detalle}")
        if not p.ok and p.como:
            print(f"      → {p.como}")
    print("\n" + ("Listo para conciliar." if not falta else
                  f"Faltan {len(falta)} puntos obligatorios: " + ", ".join(p.id for p in falta)))
    return 1 if falta else 0


if __name__ == "__main__":
    sys.exit(main())
