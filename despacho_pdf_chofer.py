# -*- coding: utf-8 -*-
"""Hoja de ruta imprimible para un chofer que no usa la APP."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
    TableStyle,
)

from despacho_pdf_pedidos import (
    AZUL, AZUL_OSCURO, GRIS_CLARO, _cantidad, _estilos, _fecha_visible,
    _hhmm, _parrafo, _pie, _ruta_logo_pdf, _safe, _totales, _viaje,
)


def _estilos_chofer():
    st = _estilos()
    st["chofer_titulo"] = ParagraphStyle(
        "ChoferTitulo", parent=st["titulo"], fontSize=19, leading=22)
    st["chofer_unidad"] = ParagraphStyle(
        "ChoferUnidad", parent=st["unidad"], fontSize=17, leading=20)
    st["chofer_dato"] = ParagraphStyle(
        "ChoferDato", parent=st["dato"], fontSize=9.0, leading=11.2)
    st["chofer_producto"] = ParagraphStyle(
        "ChoferProducto", parent=st["producto"], fontSize=8.7, leading=10.8)
    st["chofer_firma"] = ParagraphStyle(
        "ChoferFirma", parent=st["dato"], fontSize=7.8, leading=12.0,
        textColor=colors.HexColor("#34495e"))
    st["chofer_caja"] = ParagraphStyle(
        "ChoferCaja", parent=st["chofer_dato"], fontSize=9.2, leading=13.0,
        backColor=colors.HexColor("#e8f0f8"),
        borderColor=colors.HexColor("#9fb3c8"), borderWidth=0.6,
        borderPadding=6, spaceBefore=1, spaceAfter=4)
    return st


def _bloque_chofer(parada, numero, st):
    """Un pedido con datos de entrega y espacio para marcar/firmar."""
    cita = _hhmm(parada.get("hora_comprometida"))
    eta = _hhmm(parada.get("llegada"))
    cliente = parada.get("cliente_nombre") or ""
    contacto = parada.get("contacto_nombre") or ""
    telefono = parada.get("contacto_telefono") or ""
    direccion = parada.get("direccion") or ""
    distrito = parada.get("distrito") or ""
    referencia = parada.get("referencia") or ""
    observaciones = parada.get("observaciones") or ""
    filas = [[
        _parrafo("#%d" % numero, st["pedido"]),
        _parrafo("PEDIDO %s" % _safe(parada.get("numero_pedido")),
                 st["pedido"]),
        _parrafo("CITA: %s<br/>LLEGADA: %s" % (
            _safe(cita or "—"), _safe(eta or "—")), st["cita"]),
    ]]
    spans = []
    filas.append([_parrafo(
        "<b>Cliente:</b> %s" % (_safe(cliente) or "—"),
        st["chofer_dato"]), "", ""])
    spans.append((0, 1, 2, 1))
    contacto_txt = []
    if contacto and contacto != cliente:
        contacto_txt.append("<b>Contacto:</b> " + _safe(contacto))
    if telefono:
        contacto_txt.append("<b>Teléfono:</b> " + _safe(telefono))
    if contacto_txt:
        filas.append([_parrafo(
            " &nbsp;·&nbsp; ".join(contacto_txt), st["chofer_dato"]), "", ""])
        spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    direccion_txt = _safe(direccion) or "—"
    if distrito:
        direccion_txt += " &nbsp;·&nbsp; " + _safe(distrito)
    filas.append([_parrafo(
        "<b>Dirección:</b> %s" % direccion_txt, st["chofer_dato"]), "", ""])
    spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    if referencia:
        filas.append([_parrafo(
            "<b>Referencia:</b> %s" % _safe(referencia),
            st["chofer_dato"]), "", ""])
        spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    if observaciones:
        filas.append([_parrafo(
            "<b>Observaciones del pedido:</b> %s" % _safe(observaciones),
            st["chofer_dato"]), "", ""])
        spans.append((0, len(filas) - 1, 2, len(filas) - 1))
    filas.append([_parrafo(
        "<b>Bultos:</b> %d" % int(parada.get("bultos") or 0),
        st["chofer_dato"]), "", ""])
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
                     st["chofer_producto"]),
            "",
        ])
        spans.append((1, fila, 2, fila))
    if not parada.get("detalles"):
        fila = len(filas)
        filas.append([_parrafo("—", st["tabla_centro"]),
                      _parrafo("Sin detalle de productos.", st["chofer_producto"]), ""])
        spans.append((1, fila, 2, fila))

    for texto in (
        "<b>[&nbsp;&nbsp;] ENTREGADO</b> &nbsp;&nbsp; "
        "<b>[&nbsp;&nbsp;] NO ENTREGADO</b> &nbsp;&nbsp; "
        "Hora de entrega: ____________",
        "<b>Recibió (nombre y firma):</b> "
        "____________________________________________________________",
        "<b>Observaciones:</b> "
        "________________________________________________________________________",
    ):
        fila = len(filas)
        filas.append([_parrafo(texto, st["chofer_firma"]), "", ""])
        spans.append((0, fila, 2, fila))
    ultima_fila = len(filas) - 1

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
        ("BACKGROUND", (0, fila_cab), (-1, fila_cab), colors.HexColor("#e8f0f8")),
        ("LINEABOVE", (0, fila_cab), (-1, fila_cab), 0.5,
         colors.HexColor("#b8c7d9")),
        ("LINEBELOW", (0, fila_cab), (-1, fila_cab), 0.4,
         colors.HexColor("#b8c7d9")),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#9fb3c8")),
        # Espacio para escribir la recepción y observaciones a mano.
        ("BOTTOMPADDING", (0, ultima_fila), (-1, ultima_fila), 8),
        ("TOPPADDING", (0, ultima_fila - 1), (-1, ultima_fila), 5),
    ]
    ordenes.extend(("SPAN", (a, b), (c, d)) for a, b, c, d in spans)
    tabla.setStyle(TableStyle(ordenes))
    return tabla


def generar_pdf_chofer(ruta_archivo, fecha_iso, id_vehiculo, rutas,
                       conductor="", tipo_unidad=""):
    """Genera un PDF con todos los viajes activos de una unidad en una fecha."""
    try:
        idv = int(id_vehiculo)
    except Exception:
        raise ValueError("La unidad seleccionada no es válida.")
    rutas_u = [
        r for r in (rutas or [])
        if str(r.get("fecha_entrega") or "")[:10] == str(fecha_iso or "")[:10]
        and int(r.get("id_vehiculo") or 0) == idv
        and (r.get("paradas") or [])
    ]
    if not rutas_u:
        raise ValueError(
            "La unidad no tiene viajes activos con paradas para la fecha.")
    rutas_u.sort(key=lambda r: (
        _hhmm(r.get("salida")) or "99:99",
        int(r.get("viaje_num") or 1),
        int(r.get("id") or 0),
    ))
    ruta_archivo = Path(ruta_archivo)
    ruta_archivo.parent.mkdir(parents=True, exist_ok=True)
    st = _estilos_chofer()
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
        title="Hoja de ruta del chofer %s" % fecha_iso,
        author="Control de Flota",
    )
    story = []
    placa = str(rutas_u[0].get("placa") or "Unidad")
    unidad_txt = placa + (
        (" · " + str(tipo_unidad).capitalize()) if tipo_unidad else "")
    story.append(_parrafo("HOJA DE RUTA DEL CHOFER", st["chofer_titulo"]))
    story.append(_parrafo(
        "Fecha: %s &nbsp;·&nbsp; Unidad: %s" % (
            _safe(_fecha_visible(fecha_iso)), _safe(unidad_txt)),
        st["subtitulo"]))
    story.append(Spacer(1, 2 * mm))
    story.append(_parrafo(
        "<b>CHOFER:</b> %s<br/><b>Viajes activos:</b> %d &nbsp;·&nbsp; "
        "<b>Pedidos:</b> %d" % (
            _safe(conductor or "—"), len(rutas_u),
            sum(len(r.get("paradas") or []) for r in rutas_u)),
        st["chofer_caja"]))
    story.append(Spacer(1, 2.5 * mm))
    story.append(_parrafo(
        "Marca cada entrega en las casillas y anota la hora, el nombre y la "
        "firma de quien recibe. Los pedidos de cada viaje están en el orden "
        "de entrega de la ruta.", st["chofer_dato"]))

    for indice, r in enumerate(rutas_u):
        if indice:
            story.append(PageBreak())
        salida = _hhmm(r.get("salida"))
        regreso = _hhmm(r.get("regreso"))
        paradas = r.get("paradas") or []
        productos, unidades, bultos = _totales(r)
        story.append(Spacer(1, 3 * mm))
        story.append(_parrafo(
            "VIAJE %s" % _safe(_viaje(r)), st["chofer_unidad"]))
        story.append(Spacer(1, 1.5 * mm))
        caja_ruta = Table(
            [[_parrafo("SALIDA DE LA UNIDAD", st["etiqueta_blanca"]),
              _parrafo(_safe(salida or "—"), st["hora_blanca"]),
              _parrafo(
                  "<b>Regreso estimado:</b> %s<br/>"
                  "<b>Paradas:</b> %d &nbsp;·&nbsp; <b>Bultos:</b> %d" % (
                      _safe(regreso or "—"), len(paradas), bultos),
                  st["blanco"])]],
            colWidths=[55 * mm, 32 * mm, 95 * mm],
        )
        caja_ruta.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), AZUL),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(caja_ruta)
        story.append(Spacer(1, 2 * mm))
        story.append(_parrafo(
            "<b>Pedidos:</b> %d &nbsp;·&nbsp; <b>Cantidad de productos:</b> %d "
            "&nbsp;·&nbsp; <b>Unidades:</b> %s &nbsp;·&nbsp; <b>Bultos:</b> %d" % (
                len(paradas), productos, _safe(_cantidad(unidades)), bultos),
            st["nota"]))
        story.append(Spacer(1, 2.5 * mm))
        for numero, parada in enumerate(paradas, start=1):
            story.append(KeepTogether([
                _bloque_chofer(parada, numero, st),
                Spacer(1, 2.8 * mm),
            ]))
        story.append(Spacer(1, 2 * mm))
        story.append(_parrafo(
            "<b>Firma del chofer / cierre de ruta:</b> "
            "____________________________________ &nbsp;&nbsp; "
            "<b>Hora de regreso:</b> ____________", st["chofer_firma"]))
        story.append(Spacer(1, 3 * mm))
        story.append(_parrafo(
            "<b>Observaciones generales del viaje:</b> "
            "______________________________________________________________________",
            st["chofer_firma"]))

    def pie_pagina(canvas, doc_actual):
        _pie(canvas, doc_actual, logo_pdf, logo_largo, logo_alto, generado)

    doc.build(story, onFirstPage=pie_pagina, onLaterPages=pie_pagina)
    return {
        "ruta": str(ruta_archivo), "fecha": str(fecha_iso)[:10],
        "placa": placa, "viajes": len(rutas_u),
        "pedidos": sum(len(r.get("paradas") or []) for r in rutas_u),
    }
