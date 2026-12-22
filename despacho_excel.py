# -*- coding: utf-8 -*-
"""Lectura, normalización y validación de REPORTE PEDIDOS.xlsx.

El archivo puede traer varias filas por pedido (una por producto). Este módulo
agrupa esas filas en un pedido y deja el detalle de productos. También detecta
la fila de encabezados, interpreta fechas/horas de Excel y valida la inversión
aparente de las columnas de cliente/RUC.

No escribe en la base de datos: devuelve un diccionario de análisis que la
ventana de vista previa revisa y confirma.
"""
from __future__ import annotations

import hashlib
import json
import re
import unicodedata
from collections import OrderedDict
from datetime import date, datetime, time, timedelta
from pathlib import Path

try:
    from openpyxl import load_workbook
    from openpyxl.utils.datetime import from_excel
except Exception:  # se informa al usarlo, no al importar
    load_workbook = None
    from_excel = None


# =========================================================
# ENCABEZADOS
# =========================================================
# Se comparan sin tildes, mayúsculas ni signos. Así funcionan encabezados como
# "Nro Pedido", "N° Pedido", "Número de contacto", etc.
ALIASES = {
    "item_docu": {
        "itemdocu", "item docu", "item", "item documento",
    },
    "numero_pedido": {
        "nro pedido", "nro de pedido", "numero pedido", "numero de pedido",
        "n pedido", "n de pedido", "nro", "pedido", "numero",
    },
    "fecha_pedido": {
        "fecha", "fecha creacion pedido", "fecha de creacion pedido",
        "fecha registro",
    },
    "serie_numero": {
        "serienumero", "serie numero", "serie y numero", "serie",
    },
    "ruc_cliente": {
        "ruc codcliente", "ruc cliente", "ruc", "codcliente", "cod cliente",
        "codigo cliente", "codigo del cliente", "codigo de cliente",
        "ruc o codcliente", "ruc cod cliente",
    },
    "nombre_cliente": {
        "nomcliente", "nombre cliente", "nombre del cliente", "razon social",
        "cliente", "nombre de cliente",
    },
    "descripcion_producto": {
        "descripcion producto", "descripcion del producto", "producto",
        "descripcion", "detalle producto", "descripcion de producto",
    },
    "categoria": {
        "grupo01", "grupo 01", "grupo 1", "categoria", "rubro", "familia",
        "linea producto",
    },
    "cantidad": {
        "cantidad", "cant", "unidades", "qty",
    },
    "fecha_entrega": {
        "fecha pedido", "fecha de entrega", "fecha entrega",
        "fecha compromiso", "fecha de compromiso", "fecha de despacho",
    },
    "hora_entrega": {
        "hora", "hora de entrega", "hora entrega", "hora compromiso",
        "hora de compromiso", "hora de despacho",
    },
    "direccion": {
        "direccion", "direccion de entrega", "direccion entrega",
        "domicilio", "domicilio de entrega", "direccion destino",
    },
    "distrito": {
        "distrito", "distrito de entrega", "zona", "zona entrega",
    },
    "referencia": {
        "referencia", "referencia de entrega", "referencia entrega",
        "referencias", "detalle direccion", "indicaciones", "referencia domicilio",
    },
    "contacto_nombre": {
        "nombre contacto", "nombre de contacto", "nombre del contacto",
        "contacto nombre", "persona contacto", "persona de contacto",
        "contacto entrega", "contacto de entrega", "nombre persona contacto",
    },
    "contacto_telefono": {
        "numero contacto", "numero de contacto", "nro contacto",
        "nro de contacto", "numero del contacto", "telefono",
        "telefono contacto", "telefono de contacto", "celular",
        "numero celular", "whatsapp", "telefono celular",
        "numero de celular", "contacto telefono", "telefono del contacto",
    },
    "contacto": {
        "contacto", "contacto cliente", "contacto del cliente",
        "datos contacto", "datos de contacto",
    },
}

# Para detectar el encabezado bastan estas columnas; el resto puede faltar en
# una exportación concreta y se informará.
COLUMNAS_MINIMAS = {"numero_pedido", "descripcion_producto", "cantidad"}


def _norm_header(valor):
    texto = unicodedata.normalize("NFKD", str(valor or "")).encode(
        "ascii", "ignore").decode("ascii")
    texto = texto.replace("°", " ").replace("º", " ")
    texto = re.sub(r"[^a-zA-Z0-9]+", " ", texto.lower())
    return " ".join(texto.split())


def _alias_a_canonico():
    mapa = {}
    for canonico, alias in ALIASES.items():
        for nombre in alias:
            mapa[_norm_header(nombre)] = canonico
    return mapa


_ALIAS_CANONICO = _alias_a_canonico()


# =========================================================
# CONVERSIÓN DE CELDAS
# =========================================================
def texto(valor):
    """Texto limpio, sin saltos ni espacios repetidos."""
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return "Sí" if valor else "No"
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    if isinstance(valor, datetime):
        return valor.isoformat(sep=" ")
    if isinstance(valor, date):
        return valor.isoformat()
    if isinstance(valor, time):
        return valor.strftime("%H:%M:%S")
    return " ".join(str(valor).replace("\u00a0", " ").split()).strip()


def numero_pedido_texto(valor):
    """El Nro Pedido sempre se guarda como texto, sin perder ceros."""
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return ""
    if isinstance(valor, int):
        return str(valor)
    if isinstance(valor, float):
        if valor.is_integer():
            return str(int(valor))
        return str(valor)
    s = texto(valor)
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s.strip()


def numero(valor):
    """Convierte a float de forma tolerante; devuelve None si no es número."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    s = texto(valor).replace("S/", "").replace("s/", "").replace("$", "")
    s = s.replace(" ", "").replace(",", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None
    try:
        return float(m.group(0))
    except Exception:
        return None


def fecha(valor):
    """Devuelve datetime.date o lanza ValueError."""
    if valor is None or texto(valor) == "":
        raise ValueError("fecha vacía")
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        if from_excel is None:
            raise ValueError("openpyxl no disponible para fecha serial")
        convertido = from_excel(valor)
        if isinstance(convertido, datetime):
            return convertido.date()
        if isinstance(convertido, date):
            return convertido
        raise ValueError("fecha serial inválida")
    s = texto(valor)
    for formato in (
        "%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d",
        "%d/%m/%Y %H:%M:%S", "%d/%m/%y %H:%M:%S", "%Y-%m-%d %H:%M:%S",
        "%d/%m/%Y %H:%M", "%d/%m/%y %H:%M",
    ):
        try:
            return datetime.strptime(s, formato).date()
        except ValueError:
            continue
    raise ValueError("fecha no reconocida: %r" % s)


def hora(valor):
    """Devuelve datetime.time o lanza ValueError.

    Excel puede entregar un datetime del tipo 1900-01-02 09:00 para el valor
    visual 9:00 a. m. (serial 2.375). En ese caso se toma solo la hora.
    """
    if valor is None or texto(valor) == "":
        raise ValueError("hora vacía")
    if isinstance(valor, datetime):
        return valor.time().replace(microsecond=0)
    if isinstance(valor, time):
        return valor.replace(microsecond=0)
    if isinstance(valor, timedelta):
        total = valor.total_seconds()
        total %= 86400
        return (datetime.min + timedelta(seconds=total)).time()
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        # En Excel la fracción es la hora: 0.375 = 09:00. Se ignora la parte
        # entera (la fecha ficticia que a veces devuelve openpyxl).
        fraccion = float(valor) - int(float(valor))
        if fraccion < 0:
            fraccion += 1
        segundos = int(round(fraccion * 86400))
        segundos = max(0, min(86399, segundos))
        return time(segundos // 3600, (segundos % 3600) // 60, segundos % 60)
    s = texto(valor).lower()
    s = s.replace("a. m.", "am").replace("p. m.", "pm")
    s = s.replace("a.m.", "am").replace("p.m.", "pm")
    s = s.replace(".", "").replace(" ", "")
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?(am|pm)?$", s)
    if not m:
        m = re.match(r"^(\d{1,2})(am|pm)$", s)
        if not m:
            raise ValueError("hora no reconocida: %r" % texto(valor))
        hh = int(m.group(1))
        mm = 0
        ss = 0
        marca = m.group(2)
    else:
        hh = int(m.group(1))
        mm = int(m.group(2))
        ss = int(m.group(3) or 0)
        marca = m.group(4)
    if marca == "pm" and hh < 12:
        hh += 12
    if marca == "am" and hh == 12:
        hh = 0
    if not (0 <= hh <= 23 and 0 <= mm <= 59 and 0 <= ss <= 59):
        raise ValueError("hora fuera de rango: %r" % texto(valor))
    return time(hh, mm, ss)


def fecha_iso(valor):
    return fecha(valor).isoformat()


def hora_iso(valor):
    return hora(valor).strftime("%H:%M:%S")


def fecha_visible(valor):
    if not valor:
        return ""
    try:
        return fecha(valor).strftime("%d/%m/%Y")
    except Exception:
        return str(valor)


def hora_visible(valor):
    if not valor:
        return ""
    try:
        return hora(valor).strftime("%H:%M")
    except Exception:
        return str(valor)


def _json_seguro(valor):
    return json.dumps(valor, ensure_ascii=False, default=str)


def _es_identificador_numerico(valor):
    s = texto(valor)
    if not s:
        return False
    s = re.sub(r"[\s-]", "", s)
    return s.isdigit() and len(s) in (8, 11)


def _parece_codigo(valor):
    """Código corto (T00031, C001, etc.), distinto de un nombre o apellido."""
    s = texto(valor)
    if not s or " " in s:
        return False
    if _es_identificador_numerico(s):
        return False
    if not any(ch.isdigit() for ch in s):
        return False
    if len(s) > 24:
        return False
    return bool(re.fullmatch(r"[A-Za-z0-9._/-]+", s))


def _puntaje_nombre(valor):
    """Heurística para distinguir un nombre de un código cuando ambos son texto."""
    s = texto(valor)
    if not s:
        return -999.0
    palabras = s.split()
    letras = sum(1 for ch in s if ch.isalpha())
    digitos = sum(1 for ch in s if ch.isdigit())
    puntaje = min(letras, 30) * 0.1
    if len(palabras) > 1:
        puntaje += 6.0 + min(len(palabras) - 1, 3) * 2.0
    puntaje -= min(digitos, 10) * 0.8
    if any(ch.islower() for ch in s):
        puntaje += 1.0
    if re.search(r"\b(S\.?A\.?C\.?|S\.?A\.?|E\.?I\.?R\.?L\.?)\b", s.upper()):
        puntaje += 2.0
    if _parece_codigo(s):
        puntaje -= 10.0
    return puntaje


def resolver_cliente(ruc_o_codigo, nombre):
    """Resuelve las dos columnas pese a que el Excel las traiga invertidas.

    Devuelve (nombre, ruc, codigo). Se apoya en el contenido, no en el orden de
    las columnas: un RUC tiene 8 u 11 dígitos; un nombre tiene texto; un código
    corto como T00031 no es un nombre aunque venga en la columna NomCliente.
    """
    a = texto(ruc_o_codigo)
    b = texto(nombre)

    def tipo(valor):
        if not valor:
            return "vacio"
        if _es_identificador_numerico(valor):
            return "ruc"
        if _parece_codigo(valor):
            return "codigo"
        return "nombre"

    ta, tb = tipo(a), tipo(b)
    if ta == "ruc" and tb == "ruc":
        return "", a, b
    if ta == "ruc":
        return (b if tb == "nombre" else ""), a, (b if tb == "codigo" else "")
    if tb == "ruc":
        return (a if ta == "nombre" else ""), b, (a if ta == "codigo" else "")

    if ta == "nombre" and tb == "nombre":
        # Dos nombres: no se inventa un código. Se elige el que más "parece"
        # nombre; en empate se conserva la columna NomCliente.
        if _puntaje_nombre(a) > _puntaje_nombre(b) + 0.5:
            return a, "", ""
        return b, "", ""
    if ta == "nombre":
        return a, "", (b if tb == "codigo" else "")
    if tb == "nombre":
        return b, "", (a if ta == "codigo" else "")
    if ta == "codigo" and tb == "codigo":
        # Sin nombre reconocible: no se convierte un código en nombre.
        return "", "", (b or a)
    return (a if ta == "nombre" else (b if tb == "nombre" else "")), "", (a if ta == "codigo" else (b if tb == "codigo" else ""))


# =========================================================
# LECTURA DEL LIBRO
# =========================================================
def _detectar_encabezado(ws):
    """Busca una fila con las columnas mínimas en las primeras 40 filas."""
    # En modo read_only openpyxl puede devolver max_column=None aunque el
    # archivo sí tenga columnas dimensionadas. Se itera por filas en vez de
    # confiar en max_column/max_row.
    try:
        filas = ws.iter_rows(min_row=1, max_row=60, values_only=True)
    except Exception:
        return None
    for fila, valores in enumerate(filas, start=1):
        if not valores:
            continue
        headers = [texto(v) for v in valores]
        mapa = {}
        for indice, header in enumerate(headers, start=1):
            canonico = _ALIAS_CANONICO.get(_norm_header(header))
            if canonico and canonico not in mapa:
                mapa[canonico] = indice
        if COLUMNAS_MINIMAS.issubset(mapa.keys()):
            return fila, headers, mapa
    return None


def _filas_para_ia(ws, max_filas=15):
    """Primeras filas para el respaldo de Gemini; enmascara teléfonos/IDs."""
    filas = []
    try:
        iterador = ws.iter_rows(min_row=1, max_row=max_filas, values_only=True)
    except Exception:
        return filas
    for numero, valores in enumerate(iterador, start=1):
        celdas = []
        for valor in (valores or []):
            s = texto(valor)
            if not s:
                celdas.append("")
                continue
            # No enviar teléfonos/documentos largos. El resto se acota para
            # no gastar tokens con direcciones o textos extensos.
            digitos = re.sub(r"\D", "", s)
            if len(digitos) >= 7 and re.fullmatch(r"[\d\s+()./-]+", s):
                s = "***"
            celdas.append(s[:80])
        filas.append({"fila": numero, "celdas": celdas})
    return filas


def _detectar_encabezado_con_ia(ws):
    """Respaldo con Gemini cuando las reglas no reconocen los encabezados.

    La IA solo propone la fila y el mapeo; el resultado se valida igual que el
    mapeo convencional (columnas existentes y columnas mínimas presentes).
    """
    try:
        from openpyxl.utils import column_index_from_string
        import ia_gemini
    except Exception:
        return None
    filas = _filas_para_ia(ws)
    if not filas:
        return None
    try:
        datos = ia_gemini.analizar_encabezados_excel(filas, hoja=getattr(ws, "title", ""))
    except Exception:
        datos = None
    if not isinstance(datos, dict):
        return None
    try:
        fila = int(datos.get("fila_encabezado"))
    except Exception:
        return None
    if fila < 1:
        return None
    try:
        encabezado = next(ws.iter_rows(min_row=fila, max_row=fila, values_only=True))
    except Exception:
        return None
    headers = [texto(v) for v in (encabezado or [])]
    mapa = {}
    columnas = datos.get("columnas") if isinstance(datos.get("columnas"), dict) else {}
    for canonico, columna in columnas.items():
        canonico = {
            "cliente_ruc": "ruc_cliente",
            "cliente_nombre": "nombre_cliente",
        }.get(canonico, canonico)
        if canonico not in ALIASES or columna is None:
            continue
        c = texto(columna).upper()
        indice = None
        if re.fullmatch(r"[A-Z]{1,3}", c):
            try:
                indice = column_index_from_string(c)
            except Exception:
                indice = None
        elif c.isdigit():
            indice = int(c)
        else:
            for i, h in enumerate(headers, start=1):
                if _norm_header(h) == _norm_header(c):
                    indice = i
                    break
        if indice and 1 <= indice <= len(headers):
            mapa[canonico] = indice
    # Completa con los encabezados que sí conoce el mapa convencional.
    for i, h in enumerate(headers, start=1):
        canonico = _ALIAS_CANONICO.get(_norm_header(h))
        if canonico and canonico not in mapa:
            mapa[canonico] = i
    if COLUMNAS_MINIMAS.issubset(mapa.keys()):
        return fila, headers, mapa
    return None


def _valor_fila(valores, mapa, canonico):
    col = mapa.get(canonico)
    if not col or col > len(valores):
        return None
    return valores[col - 1]


def _resolver_contacto(valores, mapa):
    """Obtiene nombre y teléfono de contacto de las columnas disponibles."""
    nombre = texto(_valor_fila(valores, mapa, "contacto_nombre"))
    telefono = texto(_valor_fila(valores, mapa, "contacto_telefono"))
    generico = texto(_valor_fila(valores, mapa, "contacto"))
    if generico:
        digitos = re.sub(r"\D", "", generico)
        if not telefono and len(digitos) >= 7:
            telefono = generico
        elif not nombre:
            nombre = generico
    return nombre, telefono


def _evaluar_pedido(pedido):
    """Calcula errores, advertencias y estado del pedido para la vista previa."""
    errores = list(pedido.get("conflictos") or [])
    advertencias = []
    incompleto = False

    if not texto(pedido.get("numero_pedido")):
        errores.append("Sin número de pedido.")
    if not texto(pedido.get("fecha_entrega")):
        errores.append("Sin fecha de entrega.")
    if not texto(pedido.get("hora_comprometida")):
        errores.append("Sin hora de entrega.")
    if not texto(pedido.get("direccion")):
        errores.append("Sin dirección de entrega.")
    if not texto(pedido.get("distrito")):
        errores.append("Sin distrito.")

    if not texto(pedido.get("cliente_nombre")):
        advertencias.append("Sin nombre de cliente.")
        incompleto = True
    if not (texto(pedido.get("cliente_ruc")) or texto(pedido.get("cliente_codigo"))):
        advertencias.append("Sin RUC o código de cliente.")
        incompleto = True
    if not texto(pedido.get("contacto_telefono")):
        advertencias.append("Sin número de contacto.")
        incompleto = True
    if texto(pedido.get("cliente_nombre")).upper() == "CLIENTE VARIOS":
        advertencias.append("Cliente genérico 'CLIENTE VARIOS'; validar identificación.")
        incompleto = True

    direccion = texto(pedido.get("direccion")).upper()
    if re.search(r"\b(RECOJO|RECOGE|RECOGER|RETIRO)\b", direccion):
        advertencias.append(
            "La dirección contiene RECOJO/RETIRO; se tratará como delivery, "
            "pero debe confirmarse la dirección real.")

    detalles = pedido.get("detalles") or []
    if not detalles:
        errores.append("Sin líneas de producto.")
    for detalle in detalles:
        cant = detalle.get("cantidad")
        if cant is None:
            errores.append("Cantidad inválida para '%s'." %
                           (detalle.get("descripcion_producto") or "producto sin nombre"))
        elif float(cant) <= 0:
            errores.append("Cantidad menor o igual a cero para '%s'." %
                           (detalle.get("descripcion_producto") or "producto sin nombre"))
        if not texto(detalle.get("descripcion_producto")):
            errores.append("Línea de producto sin descripción.")

    pedido["errores"] = errores
    pedido["advertencias"] = advertencias
    pedido["incompleto"] = incompleto
    pedido["estado"] = "error" if errores else ("advertencia" if advertencias else "ok")
    return pedido


def evaluar_pedido(pedido):
    """Versión pública para la ventana de correcciones."""
    return _evaluar_pedido(pedido)


def _elegir_unico(valores, nombre_campo, conflictos, transformar=None):
    """Elige un único valor no vacío; si hay distintos, anota el conflicto."""
    vistos = []
    for valor in valores:
        if valor is None:
            continue
        limpio = transformar(valor) if transformar else texto(valor)
        if limpio in ("", None):
            continue
        if limpio not in vistos:
            vistos.append(limpio)
    if len(vistos) > 1:
        conflictos.append(
            "El pedido tiene valores distintos de %s: %s" % (nombre_campo, " / ".join(vistos[:4])))
    return vistos[0] if vistos else ""


# =========================================================
# ANÁLISIS
# =========================================================
def analizar_archivo(ruta):
    """Lee un Excel y devuelve el análisis agrupado por Nro Pedido.

    Lanza ValueError si no encuentra un encabezado válido o el archivo no se
    puede leer. No escribe en la base.
    """
    if load_workbook is None:
        raise ValueError("Falta openpyxl. Instálalo con: pip install openpyxl")
    ruta = Path(ruta)
    if not ruta.exists():
        raise ValueError("No existe el archivo: %s" % ruta)

    try:
        wb = load_workbook(ruta, data_only=True, read_only=True)
    except Exception as e:
        raise ValueError("No se pudo abrir el Excel: %s" % e)

    try:
        detectado = None
        reconocimiento_ia = False
        for ws in wb.worksheets:
            encabezado = _detectar_encabezado(ws)
            if encabezado is not None:
                detectado = (ws, *encabezado, False)
                break
        if detectado is None:
            # Respaldo con la integración Gemini existente. Solo se usa si las
            # reglas convencionales no encontraron el encabezado.
            for ws in wb.worksheets:
                encabezado = _detectar_encabezado_con_ia(ws)
                if encabezado is not None:
                    detectado = (ws, *encabezado, True)
                    reconocimiento_ia = True
                    break
        if detectado is None:
            raise ValueError(
                "No se encontró la fila de encabezados, ni con las reglas ni con "
                "el respaldo de IA. Se esperaban columnas como 'Nro Pedido', "
                "'Descripcion Producto' y 'Cantidad'.")

        ws, fila_encabezado, headers, mapa, reconocimiento_ia = detectado
        grupos = OrderedDict()
        filas_detectadas = 0
        errores_filas = []
        total_unidades = 0.0
        total_lineas = 0

        filas = ws.iter_rows(min_row=fila_encabezado + 1, values_only=True)
        for numero_fila, valores in enumerate(filas, start=fila_encabezado + 1):
            if not any(v is not None and texto(v) != "" for v in valores):
                continue
            filas_detectadas += 1

            crudo = {}
            for idx, header in enumerate(headers):
                if header:
                    crudo[header] = valores[idx] if idx < len(valores) else None

            pedido_num = numero_pedido_texto(_valor_fila(valores, mapa, "numero_pedido"))
            descripcion = texto(_valor_fila(valores, mapa, "descripcion_producto"))
            cant = numero(_valor_fila(valores, mapa, "cantidad"))

            if not pedido_num:
                if descripcion or cant is not None:
                    errores_filas.append(
                        "Fila %s: hay producto/cantidad pero no hay Nro Pedido." % numero_fila)
                continue

            if not descripcion and cant is None:
                errores_filas.append(
                    "Fila %s: el pedido %s no tiene descripción ni cantidad." %
                    (numero_fila, pedido_num))
                continue

            cliente_nombre, cliente_ruc, cliente_codigo = resolver_cliente(
                _valor_fila(valores, mapa, "ruc_cliente"),
                _valor_fila(valores, mapa, "nombre_cliente"),
            )
            contacto_nombre, contacto_telefono = _resolver_contacto(valores, mapa)

            detalle = {
                "linea_origen": numero_fila,
                "item_docu": texto(_valor_fila(valores, mapa, "item_docu")),
                "serie_numero": texto(_valor_fila(valores, mapa, "serie_numero")),
                "descripcion_producto": descripcion,
                "categoria": texto(_valor_fila(valores, mapa, "categoria")),
                "cantidad": cant,
                "datos_origen": crudo,
            }
            total_lineas += 1
            if cant is not None:
                total_unidades += cant

            grupo = grupos.get(pedido_num)
            if grupo is None:
                grupo = {
                    "numero_pedido": pedido_num,
                    "filas": [],
                }
                grupos[pedido_num] = grupo
            grupo["filas"].append({
                "fila": numero_fila,
                "crudo": crudo,
                "cliente_nombre": cliente_nombre,
                "cliente_ruc": cliente_ruc,
                "cliente_codigo": cliente_codigo,
                "contacto_nombre": contacto_nombre,
                "contacto_telefono": contacto_telefono,
                "direccion": texto(_valor_fila(valores, mapa, "direccion")),
                "distrito": texto(_valor_fila(valores, mapa, "distrito")),
                "referencia": texto(_valor_fila(valores, mapa, "referencia")),
                "fecha_entrega": _valor_fila(valores, mapa, "fecha_entrega"),
                "hora_entrega": _valor_fila(valores, mapa, "hora_entrega"),
                "fecha_pedido": _valor_fila(valores, mapa, "fecha_pedido"),
                "detalle": detalle,
            })

        pedidos = []
        conflictos_fecha_hora = 0
        for pedido_num, grupo in grupos.items():
            filas_grupo = grupo["filas"]
            conflictos = []
            conflictos_fh = []

            fechas = []
            horas = []
            for item in filas_grupo:
                try:
                    fechas.append(fecha(item["fecha_entrega"]).isoformat())
                except Exception:
                    fechas.append("")
                try:
                    horas.append(hora(item["hora_entrega"]).strftime("%H:%M:%S"))
                except Exception:
                    horas.append("")
            fecha_entrega = _elegir_unico(fechas, "fecha de entrega", conflictos)
            hora_entrega = _elegir_unico(horas, "hora de entrega", conflictos)
            if len({x for x in fechas if x}) > 1 or len({x for x in horas if x}) > 1:
                conflictos_fh = [c for c in conflictos if "fecha de entrega" in c or "hora de entrega" in c]
                conflictos_fecha_hora += 1

            cliente_nombre = _elegir_unico(
                [x["cliente_nombre"] for x in filas_grupo], "cliente", conflictos)
            cliente_ruc = _elegir_unico(
                [x["cliente_ruc"] for x in filas_grupo], "RUC", conflictos)
            cliente_codigo = _elegir_unico(
                [x["cliente_codigo"] for x in filas_grupo], "código de cliente", conflictos)
            contacto_nombre = _elegir_unico(
                [x["contacto_nombre"] for x in filas_grupo], "nombre de contacto", conflictos)
            contacto_telefono = _elegir_unico(
                [x["contacto_telefono"] for x in filas_grupo], "teléfono de contacto", conflictos)
            direccion = _elegir_unico(
                [x["direccion"] for x in filas_grupo], "dirección", conflictos)
            distrito = _elegir_unico(
                [x["distrito"] for x in filas_grupo], "distrito", conflictos)
            referencia = _elegir_unico(
                [x["referencia"] for x in filas_grupo], "referencia", conflictos)
            factor_primero = filas_grupo[0]
            fecha_pedido = ""
            try:
                fecha_pedido = fecha(factor_primero.get("fecha_pedido")).isoformat()
            except Exception:
                fecha_pedido = ""

            detalles = [x["detalle"] for x in filas_grupo]
            pedido = {
                "numero_pedido": pedido_num,
                "fecha_entrega": fecha_entrega,
                "hora_comprometida": hora_entrega,
                "modalidad_horario": "exacta",
                "fecha_pedido": fecha_pedido,
                "cliente_nombre": cliente_nombre,
                "cliente_ruc": cliente_ruc,
                "cliente_codigo": cliente_codigo,
                "contacto_nombre": contacto_nombre,
                "contacto_telefono": contacto_telefono,
                "direccion": direccion,
                "distrito": distrito,
                "referencia": referencia,
                "detalles": detalles,
                "filas_origen": len(filas_grupo),
                "cantidad_total": sum((d.get("cantidad") or 0) for d in detalles),
                "productos_distintos": len({
                    (texto(d.get("descripcion_producto")).upper(),
                     texto(d.get("categoria")).upper())
                    for d in detalles
                }),
                "conflictos": conflictos,
                "conflictos_fecha_hora": conflictos_fh,
                "datos_origen": factor_primero.get("crudo") or {},
                "existente": False,
                "id_pedido_actual": None,
                "cambios": {},
                "sin_cambios": False,
            }
            _evaluar_pedido(pedido)
            pedidos.append(pedido)

        resumen = {
            "archivo": ruta.name,
            "ruta": str(ruta),
            "archivo_hash": hashlib.sha256(ruta.read_bytes()).hexdigest(),
            "hoja": ws.title,
            "fila_encabezado": fila_encabezado,
            "reconocimiento_ia": reconocimiento_ia,
            "nota_reconocimiento": (
                "La fila de encabezados y el mapeo de columnas se reconocieron "
                "con IA. Revise la vista previa antes de importar."
                if reconocimiento_ia else ""
            ),
            "columnas_detectadas": {k: (headers[v - 1] if 0 < v <= len(headers) else "") for k, v in mapa.items()},
            "filas_detectadas": filas_detectadas,
            "pedidos_unicos": len(pedidos),
            "productos_lineas": total_lineas,
            "productos_distintos": len({
                texto(d.get("descripcion_producto")).upper()
                for p in pedidos for d in p["detalles"]
                if texto(d.get("descripcion_producto"))
            }),
            "unidades_totales": total_unidades,
            "pedidos_agrupados": sum(1 for p in pedidos if p.get("filas_origen", 0) > 1),
            "pedidos_con_error": sum(1 for p in pedidos if p["estado"] == "error"),
            "pedidos_incompletos": sum(1 for p in pedidos if p.get("incompleto")),
            "pedidos_con_advertencias": sum(1 for p in pedidos if p["advertencias"]),
            "pedidos_existentes": 0,
            "direcciones_pendientes_validacion": len(pedidos),
            "inconsistencias_fecha_hora": conflictos_fecha_hora,
            "errores_filas": errores_filas,
            "errores_encabezado": [],
            "advertencias_encabezado": [],
        }
        if "fecha_entrega" not in mapa:
            resumen["errores_encabezado"].append("No se encontró la columna FECHA PEDIDO.")
        if "hora_entrega" not in mapa:
            resumen["errores_encabezado"].append("No se encontró la columna HORA.")
        if "direccion" not in mapa:
            resumen["errores_encabezado"].append("No se encontró la columna DIRECCION.")
        if "distrito" not in mapa:
            resumen["errores_encabezado"].append("No se encontró la columna DISTRITO.")
        if "contacto_telefono" not in mapa:
            resumen["advertencias_encabezado"].append(
                "No se encontró una columna de número de contacto; se podrá completar manualmente.")

        return {
            "ok": True,
            "pedidos": pedidos,
            "resumen": resumen,
            "encabezado": headers,
            "mapa": mapa,
            "hoja": ws.title,
        }
    finally:
        try:
            wb.close()
        except Exception:
            pass


def preparar_para_importacion(analisis):
    """Deja el análisis listo para persistir y recalcula estados."""
    for pedido in analisis.get("pedidos") or []:
        # El diccionario de datos_origen puede traer tipos de Excel no JSON.
        pedido["datos_origen"] = json.loads(_json_seguro(pedido.get("datos_origen") or {}))
        for detalle in pedido.get("detalles") or []:
            detalle["datos_origen"] = json.loads(_json_seguro(detalle.get("datos_origen") or {}))
        _evaluar_pedido(pedido)
    return analisis


def recalcular_resumen(analisis):
    """Recalcula los contadores después de una corrección manual en la vista previa."""
    pedidos = analisis.get("pedidos") or []
    r = analisis.setdefault("resumen", {})
    r["pedidos_unicos"] = len(pedidos)
    r["productos_lineas"] = sum(len(p.get("detalles") or []) for p in pedidos)
    r["productos_distintos"] = len({
        texto(d.get("descripcion_producto")).upper()
        for p in pedidos for d in (p.get("detalles") or [])
        if texto(d.get("descripcion_producto"))
    })
    r["unidades_totales"] = sum(
        (d.get("cantidad") or 0) for p in pedidos for d in (p.get("detalles") or []))
    r["pedidos_agrupados"] = sum(1 for p in pedidos if p.get("filas_origen", 0) > 1)
    r["pedidos_con_error"] = sum(1 for p in pedidos if p.get("estado") == "error")
    r["pedidos_incompletos"] = sum(1 for p in pedidos if p.get("incompleto"))
    r["pedidos_con_advertencias"] = sum(1 for p in pedidos if p.get("advertencias"))
    r["pedidos_existentes"] = sum(1 for p in pedidos if p.get("existente"))
    r["inconsistencias_fecha_hora"] = sum(
        1 for p in pedidos if p.get("conflictos_fecha_hora"))
    r["direcciones_pendientes_validacion"] = len(pedidos)
    return analisis
