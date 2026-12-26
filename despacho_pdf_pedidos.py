# -*- coding: utf-8 -*-
"""Hoja de preparación de pedidos por unidad/viaje para el departamento de Pedidos."""
from __future__ import annotations

import json
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
    TableStyle,
)


AZUL = colors.HexColor("#1f538d")
AZUL_OSCURO = colors.HexColor("#163b65")
AZUL_CLARO = colors.HexColor("#e8f0f8")
GRIS_CLARO = colors.HexColor("#f4f6f8")
VERDE_CLARO = colors.HexColor("#f1f8f2")
ROJO = colors.HexColor("#b03a2e")


def _iso_fecha(valor):
    if isinstance(valor, datetime):
        return valor.date().isoformat()
    if isinstance(valor, date):
        return valor.isoformat()
    return str(valor or "")[:10]


def _fecha_visible(valor):
    texto = _iso_fecha(valor)
    try:
        return datetime.strptime(texto, "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        return texto


def _hhmm(valor):
    if valor is None:
        return ""
    if hasattr(valor, "strftime"):
        return valor.strftime("%H:%M")
    texto = str(valor).strip()
    return texto[:5] if len(texto) >= 5 else texto


def _entero(valor):
    try:
        return int(valor or 0)
    except Exception:
        return 0


def _decimal(valor):
    try:
        return Decimal(str(valor).replace(",", "."))
    except (InvalidOperation, ValueError, TypeError):
        return Decimal("0")


def _cantidad(valor):
    numero = _decimal(valor)
    texto = format(numero, "f")
    if "." in texto:
        texto = texto.rstrip("0").rstrip(".")
    return texto or "0"


def _safe(valor):
    return escape(str(valor or "")).replace("\n", "<br/>")


def _viaje(ruta):
    bloque = str(ruta.get("bloque") or "").strip()
    numero = "V%s" % (ruta.get("viaje_num") or 1)
    return (bloque + " · " + numero).strip(" ·")


def _totales(ruta):
    paradas = ruta.get("paradas") or []
    productos = 0
    unidades = Decimal("0")
    bultos = 0
    for parada in paradas:
        productos += len(parada.get("detalles") or [])
        for detalle in parada.get("detalles") or []:
            unidades += _decimal(detalle.get("cantidad"))
        bultos += _entero(parada.get("bultos"))
    return productos, unidades, bultos


def _estilos():
    base = ParagraphStyle(
        "BasePedidos", fontName="Helvetica", fontSize=8.2, leading=10.2,
        textColor=colors.HexColor("#1b2631"))
    return {
        "base": base,
        "titulo": ParagraphStyle(
            "TituloPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=19, leading=22, textColor=AZUL, spaceAfter=2),
        "subtitulo": ParagraphStyle(
            "SubtituloPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=11, leading=14, textColor=colors.HexColor("#34495e")),
        "seccion": ParagraphStyle(
            "SeccionPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=13, leading=16, textColor=AZUL, spaceBefore=6, spaceAfter=4),
        "unidad": ParagraphStyle(
            "UnidadPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=16, leading=19, textColor=AZUL),
        "nota": ParagraphStyle(
            "NotaPedidos", parent=base, fontSize=8.3, leading=10.5,
            textColor=colors.HexColor("#4d5656")),
        "tabla": ParagraphStyle(
            "TablaPedidos", parent=base, fontSize=8.1, leading=10),
        "tabla_centro": ParagraphStyle(
            "TablaPedidosCentro", parent=base, fontSize=8.1, leading=10,
            alignment=TA_CENTER),
        "cabecera": ParagraphStyle(
            "CabeceraPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=8.1, leading=10, textColor=colors.white,
            alignment=TA_LEFT),
        "cabecera_centro": ParagraphStyle(
            "CabeceraPedidosCentro", parent=base, fontName="Helvetica-Bold",
            fontSize=8.1, leading=10, textColor=colors.white,
            alignment=TA_CENTER),
        "pedido": ParagraphStyle(
            "PedidoPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=10.2, leading=13, textColor=colors.white),
        "cita": ParagraphStyle(
            "CitaPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=9.2, leading=12, textColor=colors.white,
            alignment=TA_CENTER),
        "dato": ParagraphStyle(
            "DatoPedidos", parent=base, fontSize=8.4, leading=10.6),
        "producto": ParagraphStyle(
            "ProductoPedidos", parent=base, fontSize=8.3, leading=10.2),
        "producto_cab": ParagraphStyle(
            "ProductoCabPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=7.6, leading=9, textColor=colors.HexColor("#34495e")),
        "etiqueta_blanca": ParagraphStyle(
            "EtiquetaBlancaPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=7.4, leading=9, textColor=colors.white),
        "hora_blanca": ParagraphStyle(
            "HoraBlancaPedidos", parent=base, fontName="Helvetica-Bold",
            fontSize=22, leading=25, textColor=colors.white),
        "blanco": ParagraphStyle(
            "BlancoPedidos", parent=base, fontSize=8.1, leading=10.2,
            textColor=colors.white),
    }


def _ruta_logo_pdf():
    """Usa el mismo logo configurado por Cobranza y, si no, logo.png local."""
    try:
        from app_paths import CONFIG_FILE
        with open(CONFIG_FILE, "r", encoding="utf-8-sig") as fh:
            cfg = json.load(fh) or {}
        ruta = str(cfg.get("ruta_logo_cotizacion") or "").strip()
        if ruta and Path(ruta).is_file():
            return ruta
    except Exception:
        pass
    base = Path(__file__).resolve().parent
    for nombre in ("Logo.png", "logo.png", "Logo_Collie_Software.png"):
        for carpeta in (base, Path.cwd()):
            ruta = carpeta / nombre
            if ruta.is_file():
                return str(ruta)
    return ""


def _parrafo(texto, estilo):
    return Paragraph(texto, estilo)


def _bloque_pedido(parada, numero, st):
    """Devuelve una tabla con un pedido listo para imprimir."""
    tiempo_cita = _hhmm(parada.get("hora_comprometida"))
    cliente = parada.get("cliente_nombre") or ""
    contacto = parada.get("contacto_nombre") or ""
    telefono = parada.get("contacto_telefono") or ""
    direccion = (parada.get("direccion_completada")
                 or parada.get("direccion") or "")
    direccion_original = parada.get("direccion_original") or ""
    distrito = parada.get("distrito") or ""
    referencia = parada.get("referencia") or ""

    filas = [[
        _parrafo("#%d" % numero, st["pedido"]),
        _parrafo("PEDIDO %s" % _safe(parada.get("numero_pedido")), st["pedido"]),
        _parrafo("HORA DE CITA: %s" % _safe(tiempo_cita or "—"), st["cita"]),
    ]]
    spans = []
    filas.append([_parrafo(
        "<b>Cliente:</b> %s" % (_safe(cliente) or "—"), st["dato"]), "", ""])
    spans.append((0, 1, 2, 1))
    contacto_txt = []
    if contacto and contacto != cliente:
        contacto_txt.append("<b>Contacto:</b> " + _safe(contacto))
    if telefono:
        contacto_txt.append("<b>Teléfono:</b> " + _safe(telefono))
    if contacto_txt:
        filas.append([_parrafo(" &nbsp;·&nbsp; ".join(contacto_txt),
                               st["dato"]), "", ""])
        spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    direccion_txt = _safe(direccion) or "—"
    if distrito:
        direccion_txt += " &nbsp;·&nbsp; " + _safe(distrito)
    direccion_cambio = bool(
        direccion_original.strip().casefold()
        and direccion_original.strip().casefold()
        != direccion.strip().casefold())
    etiqueta_direccion = "Dirección (completada)" if direccion_cambio else "Dirección"
    filas.append([_parrafo(
        "<b>%s:</b> %s" % (etiqueta_direccion, direccion_txt), st["dato"]),
        "", ""])
    spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    if direccion_cambio:
        filas.append([_parrafo(
            "<b>Dirección original (registrada):</b> %s"
            % _safe(direccion_original), st["nota"]), "", ""])
        spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    if referencia:
        filas.append([_parrafo(
            "<b>Referencia:</b> %s" % _safe(referencia), st["dato"]), "", ""])
        spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    if _entero(parada.get("bultos")):
        filas.append([_parrafo(
            "<b>Bultos:</b> %s" % _entero(parada.get("bultos")), st["dato"]),
            "", ""])
        spans.append((0, len(filas) - 1, 2, len(filas) - 1))

    fila_cab = len(filas)
    filas.append([
        _parrafo("CANTIDAD", st["producto_cab"]),
        _parrafo("PRODUCTO", st["producto_cab"]),
        "",
    ])
    spans.append((1, fila_cab, 2, fila_cab))
    for detalle in parada.get("detalles") or []:
        fila = len(filas)
        filas.append([
            _parrafo(_safe(_cantidad(detalle.get("cantidad"))),
                     st["tabla_centro"]),
            _parrafo(_safe(detalle.get("descripcion_producto")),
                     st["producto"]),
            "",
        ])
        spans.append((1, fila, 2, fila))
    if not parada.get("detalles"):
        fila = len(filas)
        filas.append([_parrafo("—", st["tabla_centro"]),
                      _parrafo("Sin detalle de productos.", st["producto"]), ""])
        spans.append((1, fila, 2, fila))

    tabla = Table(filas, colWidths=[22 * mm, 100 * mm, 60 * mm],
                  repeatRows=1)
    ordenes = [
        ("BACKGROUND", (0, 0), (-1, 0), AZUL),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("LINEBELOW", (0, 0), (-1, 0), 0.7, AZUL_OSCURO),
        ("BACKGROUND", (0, fila_cab), (-1, fila_cab), AZUL_CLARO),
        ("LINEABOVE", (0, fila_cab), (-1, fila_cab), 0.5, colors.HexColor("#b8c7d9")),
        ("LINEBELOW", (0, fila_cab), (-1, fila_cab), 0.4, colors.HexColor("#b8c7d9")),
        ("LINEBELOW", (0, len(filas) - 1), (-1, len(filas) - 1), 0.6, AZUL),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#9fb3c8")),
    ]
    ordenes.extend(("SPAN", (a, b), (c, d)) for a, b, c, d in spans)
    tabla.setStyle(TableStyle(ordenes))
    return tabla


def _pie(canvas, doc, logo=None, logo_largo=None, logo_alto=None, generado=""):
    canvas.saveState()
    ancho = A4[0]
    alto_pagina = A4[1]
    if logo is not None and logo_largo and logo_alto:
        alto_logo = 21 * mm
        ancho_logo = alto_logo * (float(logo_largo) / float(logo_alto))
        ancho_max = 55 * mm
        if ancho_logo > ancho_max:
            ancho_logo = ancho_max
            alto_logo = ancho_logo * (float(logo_alto) / float(logo_largo))
        canvas.drawImage(
            logo, 12 * mm, alto_pagina - 11 * mm - alto_logo,
            width=ancho_logo, height=alto_logo)
    canvas.setStrokeColor(colors.HexColor("#c7d1db"))
    canvas.setLineWidth(0.4)
    canvas.line(12 * mm, 12 * mm, ancho - 12 * mm, 12 * mm)
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.HexColor("#6c757d"))
    canvas.drawCentredString(
        ancho / 2.0, 7.6 * mm,
        "Documento generado por el Sistema de Control de Flota Automotriz — %s"
        % generado)
    canvas.drawRightString(ancho - 12 * mm, 7.6 * mm,
                           "Página %d" % doc.page)
    canvas.restoreState()


def generar_pdf_pedidos(ruta_archivo, fecha_iso, rutas):
    """Genera el PDF de preparación de una fecha y devuelve un resumen."""
    fecha_iso = str(fecha_iso or "")[:10]
    rutas_fecha = [
        r for r in (rutas or [])
        if _iso_fecha(r.get("fecha_entrega")) == fecha_iso
        and (r.get("paradas") or [])
    ]
    if not rutas_fecha:
        raise ValueError("No hay rutas activas con paradas para esa fecha.")
    rutas_fecha.sort(key=lambda r: (
        _hhmm(r.get("salida")) or "99:99",
        str(r.get("placa") or ""),
        _entero(r.get("viaje_num") or 1),
        _entero(r.get("id")),
    ))
    ruta_archivo = Path(ruta_archivo)
    ruta_archivo.parent.mkdir(parents=True, exist_ok=True)
    st = _estilos()
    logo_pdf = None
    logo_largo = logo_alto = None
    try:
        ruta_logo = _ruta_logo_pdf()
        if ruta_logo:
            logo_pdf = ImageReader(ruta_logo)
            logo_largo, logo_alto = logo_pdf.getSize()
    except Exception:
        logo_pdf = None
    generado = datetime.now().strftime("%d/%m/%Y %H:%M")
    doc = SimpleDocTemplate(
        str(ruta_archivo), pagesize=A4,
        leftMargin=12 * mm, rightMargin=12 * mm,
        topMargin=36 * mm, bottomMargin=15 * mm,
        title="Preparación de pedidos %s" % _fecha_visible(fecha_iso),
        author="Control de Flota",
    )
    story = []
    story.append(_parrafo("HOJA DE PREPARACIÓN DE PEDIDOS", st["titulo"]))
    story.append(_parrafo(
        "Planificación de Despacho · %s" % _safe(_fecha_visible(fecha_iso)),
        st["subtitulo"]))
    story.append(Spacer(1, 2.5 * mm))
    story.append(_parrafo(
        "<b>Hora límite de preparación:</b> es la hora de salida de la unidad. "
        "Los pedidos de cada viaje aparecen en el orden de entrega de la ruta. "
        "La hora de cita es la referencia del cliente.",
        st["nota"]))
    story.append(Spacer(1, 3 * mm))
    story.append(_parrafo("RESUMEN DE VIAJES A PREPARAR", st["seccion"]))

    encabezados = ["Preparar antes de", "Unidad", "Viaje", "Pedidos",
                   "Bultos", "Regreso"]
    datos = [[_parrafo(h, st["cabecera_centro"]) for h in encabezados]]
    total_pedidos = 0
    total_productos = 0
    total_unidades = Decimal("0")
    total_bultos = 0
    for r in rutas_fecha:
        productos, unidades, bultos = _totales(r)
        total_pedidos += len(r.get("paradas") or [])
        total_productos += productos
        total_unidades += unidades
        total_bultos += bultos
        datos.append([
            _parrafo("<b>%s</b>" % _safe(_hhmm(r.get("salida"))),
                     st["tabla_centro"]),
            _parrafo(_safe(r.get("placa") or "—"), st["tabla_centro"]),
            _parrafo(_safe(_viaje(r)), st["tabla_centro"]),
            _parrafo(str(len(r.get("paradas") or [])), st["tabla_centro"]),
            _parrafo(str(bultos), st["tabla_centro"]),
            _parrafo(_safe(_hhmm(r.get("regreso")) or "—"), st["tabla_centro"]),
        ])
    datos.append([
        _parrafo("TOTAL", st["cabecera"]),
        "", "",
        _parrafo(str(total_pedidos), st["cabecera_centro"]),
        _parrafo(str(total_bultos), st["cabecera_centro"]),
        "",
    ])
    tabla = Table(
        datos,
        colWidths=[38 * mm, 30 * mm, 30 * mm, 22 * mm, 22 * mm, 40 * mm],
        repeatRows=1,
    )
    tabla.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), AZUL),
        ("BACKGROUND", (0, len(datos) - 1), (-1, len(datos) - 1), AZUL_OSCURO),
        ("ROWBACKGROUNDS", (0, 1), (-1, len(datos) - 2),
         [colors.white, GRIS_CLARO]),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#c4cfda")),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(tabla)
    story.append(Spacer(1, 2 * mm))
    story.append(_parrafo(
        "Total: %d pedido(s) en %d viaje(s) · %d producto(s) en detalle "
        "· %s unidad(es) · %d bulto(s)." % (
            total_pedidos, len(rutas_fecha), total_productos,
            _cantidad(total_unidades), total_bultos), st["nota"]))
    story.append(PageBreak())

    for indice, r in enumerate(rutas_fecha, start=1):
        productos, unidades, bultos = _totales(r)
        paradas = r.get("paradas") or []
        salida = _hhmm(r.get("salida"))
        regreso = _hhmm(r.get("regreso"))
        story.append(_parrafo(
            "UNIDAD %s · %s" % (_safe(r.get("placa") or "—"),
                                _safe(_viaje(r))), st["unidad"]))
        story.append(Spacer(1, 1.5 * mm))
        caja = Table(
            [[_parrafo("PREPARAR ANTES DE LA SALIDA", st["etiqueta_blanca"]),
              _parrafo(_safe(salida or "—"), st["hora_blanca"]),
              _parrafo(
                  "<b>Fecha:</b> %s<br/><b>Salida de la unidad:</b> %s<br/>"
                  "<b>Regreso estimado:</b> %s" % (
                      _safe(_fecha_visible(r.get("fecha_entrega"))),
                      _safe(salida or "—"), _safe(regreso or "—")),
                  st["blanco"])]],
            colWidths=[55 * mm, 32 * mm, 97 * mm],
        )
        caja.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), AZUL),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(caja)
        story.append(Spacer(1, 2 * mm))
        story.append(_parrafo(
            "<b>Pedidos:</b> %d &nbsp;·&nbsp; <b>Cantidad de productos:</b> %d "
            "&nbsp;·&nbsp; <b>Unidades:</b> %s &nbsp;·&nbsp; <b>Bultos:</b> %d"
            % (len(paradas), productos, _escape_num(_cantidad(unidades)), bultos),
            st["nota"]))
        revisar = sum(
            1 for p in paradas
            if str(p.get("ubicacion_estado") or "").strip().lower() == "revisar")
        aproximadas = sum(
            1 for p in paradas
            if str(p.get("ubicacion_estado") or "").strip().lower()
            == "validada_aproximada")
        if revisar:
            story.append(_parrafo(
                "<font color='#b03a2e'><b>AVISO: %d pedido(s) de este viaje tienen "
                "ubicación por revisar.</b></font>" % revisar, st["nota"]))
        if aproximadas:
            story.append(_parrafo(
                "<font color='#a05a00'><b>AVISO: %d pedido(s) tienen ubicación "
                "aproximada (calle y distrito, sin número de puerta).</b></font>"
                % aproximadas, st["nota"]))
        story.append(Spacer(1, 2.5 * mm))
        for numero, parada in enumerate(paradas, start=1):
            story.append(KeepTogether([
                _bloque_pedido(parada, numero, st),
                Spacer(1, 2.8 * mm),
            ]))
        if indice < len(rutas_fecha):
            story.append(PageBreak())

    def pie_pagina(canvas, doc_actual):
        _pie(canvas, doc_actual, logo_pdf, logo_largo, logo_alto, generado)

    doc.build(story, onFirstPage=pie_pagina, onLaterPages=pie_pagina)
    pedidos = sum(len(r.get("paradas") or []) for r in rutas_fecha)
    return {
        "ruta": str(ruta_archivo), "fecha": fecha_iso,
        "rutas": len(rutas_fecha), "pedidos": pedidos,
    }


def _escape_num(valor):
    return escape(str(valor or ""))
