# -*- coding: utf-8 -*-
"""Verifica que el build distribuible no tenga archivos/claves heredados."""
from __future__ import annotations

import json
import os
import sys

from preparar_config_local_build import es_campo_sensible


def main():
    raiz = sys.argv[1] if len(sys.argv) > 1 else os.path.join("dist", "ControlFlota")
    prohibidos = []
    for nombre in ("config_db.json", "config_licencia.json"):
        for base, _dirs, archivos in os.walk(raiz):
            if nombre in archivos:
                prohibidos.append(os.path.join(base, nombre))
    if prohibidos:
        print("ERROR: el build contiene archivos de credenciales:", prohibidos)
        raise SystemExit(1)

    ruta_cfg = os.path.join(raiz, "config_local.json")
    if os.path.exists(ruta_cfg):
        with open(ruta_cfg, "r", encoding="utf-8-sig") as fh:
            cfg = json.load(fh)
        sensibles = [k for k in cfg if es_campo_sensible(k)]
        if sensibles:
            print("ERROR: config_local.json contiene campos sensibles:", sensibles)
            raise SystemExit(1)
    print("BUILD_SIN_CREDENCIALES_OK", raiz)


if __name__ == "__main__":
    main()
