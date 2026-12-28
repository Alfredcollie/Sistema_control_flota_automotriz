# -*- coding: utf-8 -*-
"""Limpieza de credenciales que versiones anteriores dejaban en el equipo."""
from __future__ import annotations

import json
import os
import sys

CAMPOS_IA_ANTIGUOS = ("gemini_api_key", "ia_gemini_api_key", "ia_qwen_api_key")


def _quitar_campos_ia(ruta: str) -> bool:
    try:
        if not ruta or not os.path.exists(ruta):
            return False
        with open(ruta, "r", encoding="utf-8-sig") as fh:
            datos = json.load(fh)
        if not isinstance(datos, dict):
            return False
        quitados = [k for k in CAMPOS_IA_ANTIGUOS if k in datos]
        if not quitados:
            return False
        for clave in quitados:
            datos.pop(clave, None)
        temporal = ruta + ".limpio.tmp"
        with open(temporal, "w", encoding="utf-8") as fh:
            json.dump(datos, fh, ensure_ascii=False, indent=4)
        os.replace(temporal, ruta)
        return True
    except Exception:
        return False


def limpiar_credenciales_legadas():
    """Solo en la app compilada. En el código fuente no altera archivos."""
    if not getattr(sys, "frozen", False):
        return
    try:
        from app_paths import BASE_DIR, CONFIG_FILE
    except Exception:
        return
    # Archivos completos de conexión/licencias que antes se copiaban al build.
    for nombre in ("config_db.json", "config_licencia.json"):
        try:
            ruta = os.path.join(str(BASE_DIR), nombre)
            if os.path.exists(ruta):
                os.remove(ruta)
        except Exception:
            pass
    # Claves de IA antiguas en la configuración base o la del usuario.
    for ruta in (os.path.join(str(BASE_DIR), "config_local.json"), str(CONFIG_FILE)):
        _quitar_campos_ia(ruta)
