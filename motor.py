# -*- coding: utf-8 -*-
"""
MOTOR del Generador de Guías de Despacho.
Aquí está toda la lógica (leer datos, agrupar, generar Excel y PDF).
La interfaz (pantalla) está en app.py.
"""

import io
import os
import json
import zipfile
import unicodedata
from datetime import datetime

import pandas as pd
import openpyxl

from reportlab.lib.pagesizes import letter
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
)

# ===========================================================================
#  CONFIGURACIÓN  (puedes cambiar estos valores)
# ===========================================================================
CARPETA = os.path.dirname(os.path.abspath(__file__))
RUTA_PLANTILLA = os.path.join(CARPETA, "plantilla_guia.xlsx")
RUTA_CONTADOR = os.path.join(CARPETA, "contador_guias.json")

RUT_EMPRESA = "76.178.390-4"
NOMBRE_EMPRESA = "ARAMARK"   # cambia esto si tu empresa es otra
MAX_ITEMS = 30           # ítems por guía (filas 15 a 44 de la plantilla)
PRIMERA_FILA_ITEM = 15   # fila donde empieza el primer ítem en la plantilla

CELDAS = {
    "numero":     "E4",
    "fecha":      "G4",
    "senores":    "B6",
    "area":       "B7",
    "centro":     "B8",
    "direccion":  "B9",
    "ciudad":     "B10",
    "supervisor": "B11",
    "mes":        "A13",
}

MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO",
         "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

SINONIMOS = {
    "senores":    ["senor(es)", "senores", "senor", "cliente", "destinatario", "señor(es)", "señores"],
    "area":       ["area", "área"],
    "centro":     ["centro de costo", "centro de costos", "cc", "centro"],
    "direccion":  ["direccion", "dirección"],
    "ciudad":     ["ciudad"],
    "supervisor": ["supervisor"],
    "mes":        ["mes de salida", "mes", "mes salida"],
    "fecha":      ["fecha"],
    "detalle":    ["detalle", "insumo", "descripcion", "descripción", "producto", "item"],
    "cantidad":   ["cantidad", "cant", "cant.", "qty"],
}


# ===========================================================================
#  FUNCIONES
# ===========================================================================
def quitar_acentos(texto):
    texto = str(texto).strip().lower()
    return "".join(c for c in unicodedata.normalize("NFKD", texto)
                   if not unicodedata.combining(c))


def leer_contador():
    try:
        with open(RUTA_CONTADOR, "r", encoding="utf-8") as f:
            return int(json.load(f).get("ultimo", 0))
    except Exception:
        return 0


def guardar_contador(ultimo):
    with open(RUTA_CONTADOR, "w", encoding="utf-8") as f:
        json.dump({"ultimo": int(ultimo)}, f)


def cargar_base_datos(archivo):
    """Lee Excel/CSV (ruta o archivo subido) y devuelve un DataFrame normalizado."""
    nombre = getattr(archivo, "name", str(archivo)).lower()
    if nombre.endswith(".csv"):
        try:
            df = pd.read_csv(archivo, dtype=str, sep=None, engine="python")
        except Exception:
            if hasattr(archivo, "seek"):
                archivo.seek(0)
            df = pd.read_csv(archivo, dtype=str, sep=";")
    else:
        df = pd.read_excel(archivo, dtype=str)

    mapa = {}
    for col in df.columns:
        clave = quitar_acentos(col)
        for interno, opciones in SINONIMOS.items():
            if clave in opciones:
                mapa[col] = interno
                break
    df = df.rename(columns=mapa)

    for interno in SINONIMOS:
        if interno not in df.columns:
            df[interno] = ""

    df = df.fillna("")
    for c in df.columns:
        df[c] = df[c].astype(str).str.strip()
    df = df[df["detalle"] != ""].reset_index(drop=True)
    return df


def formatear_fecha(valor, fecha_global):
    if valor is None or str(valor).strip() == "":
        return fecha_global.strftime("%d-%m-%Y")
    txt = str(valor).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(txt[:19], fmt).strftime("%d-%m-%Y")
        except ValueError:
            continue
    return txt


def mes_desde_fecha(fecha_txt):
    try:
        d = datetime.strptime(fecha_txt, "%d-%m-%Y")
        return MESES[d.month - 1]
    except Exception:
        return ""


def construir_guias(df, numero_inicial, fecha_global):
    campos_grupo = ["senores", "area", "centro", "direccion",
                    "ciudad", "supervisor", "mes", "fecha"]
    guias = []
    numero = numero_inicial
    for _, grupo in df.groupby(campos_grupo, sort=False):
        filas = grupo.to_dict("records")
        for i in range(0, len(filas), MAX_ITEMS):
            bloque = filas[i:i + MAX_ITEMS]
            cab = bloque[0]
            fecha_txt = formatear_fecha(cab.get("fecha", ""), fecha_global)
            mes = cab.get("mes", "").strip().upper() or mes_desde_fecha(fecha_txt)
            guias.append({
                "numero": numero,
                "senores": cab.get("senores", ""),
                "area": cab.get("area", ""),
                "centro": cab.get("centro", ""),
                "direccion": cab.get("direccion", ""),
                "ciudad": cab.get("ciudad", ""),
                "supervisor": cab.get("supervisor", ""),
                "mes": mes,
                "fecha": fecha_txt,
                "items": [(f.get("detalle", ""), f.get("cantidad", "")) for f in bloque],
            })
            numero += 1
    return guias


def texto_numero(n):
    return f"N°{n:02d}"


def generar_excel(guia):
    wb = openpyxl.load_workbook(RUTA_PLANTILLA)
    ws = wb.active
    ws[CELDAS["numero"]] = texto_numero(guia["numero"])
    ws[CELDAS["fecha"]] = guia["fecha"]
    ws[CELDAS["senores"]] = guia["senores"]
    ws[CELDAS["area"]] = guia["area"]
    ws[CELDAS["centro"]] = guia["centro"]
    ws[CELDAS["direccion"]] = guia["direccion"]
    ws[CELDAS["ciudad"]] = guia["ciudad"]
    ws[CELDAS["supervisor"]] = guia["supervisor"]
    ws[CELDAS["mes"]] = f"MES DE SALIDA:  {guia['mes']}"
    for i, (detalle, cantidad) in enumerate(guia["items"][:MAX_ITEMS]):
        fila = PRIMERA_FILA_ITEM + i
        ws[f"B{fila}"] = detalle
        ws[f"H{fila}"] = cantidad
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def generar_pdf(guias):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter,
        leftMargin=1.5 * cm, rightMargin=1.5 * cm,
        topMargin=1.2 * cm, bottomMargin=1.2 * cm,
    )
    estilos = getSampleStyleSheet()
    normal = ParagraphStyle("n", parent=estilos["Normal"], fontSize=8, leading=10)
    chico = ParagraphStyle("c", parent=estilos["Normal"], fontSize=7, leading=8)
    titulo = ParagraphStyle("t", parent=estilos["Normal"], fontSize=12,
                            leading=14, alignment=1, fontName="Helvetica-Bold")
    ancho = letter[0] - 3 * cm
    elementos = []

    for idx, g in enumerate(guias):
        der = [
            [Paragraph(f"<b>RUT:</b> {RUT_EMPRESA}", normal)],
            [Paragraph("<b>GUÍA DE DESPACHO</b>", titulo)],
            [Paragraph(f"<b>{texto_numero(g['numero'])}</b>", titulo)],
            [Paragraph(f"<b>Fecha:</b> {g['fecha']}", normal)],
        ]
        t_der = Table(der, colWidths=[ancho * 0.45])
        t_der.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 1, colors.black),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        izq = [
            [Paragraph(f"<b>{NOMBRE_EMPRESA}</b>", normal)],
            [Paragraph("Traslado", chico)],
            [Paragraph("<b>NO CONSTITUYE VENTA</b>", chico)],
        ]
        t_izq = Table(izq, colWidths=[ancho * 0.55])
        t_izq.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        cabecera = Table([[t_izq, t_der]], colWidths=[ancho * 0.55, ancho * 0.45])
        cabecera.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
        elementos.append(cabecera)
        elementos.append(Spacer(1, 6))

        datos = [
            ["Señor(es):", g["senores"]],
            ["Área:", g["area"]],
            ["Centro de Costo:", g["centro"]],
            ["Dirección:", g["direccion"]],
            ["Ciudad:", g["ciudad"]],
            ["Supervisor:", g["supervisor"]],
        ]
        t_datos = Table(datos, colWidths=[ancho * 0.22, ancho * 0.78])
        t_datos.setStyle(TableStyle([
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
            ("BOX", (0, 0), (-1, -1), 0.5, colors.black),
            ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        elementos.append(t_datos)
        elementos.append(Spacer(1, 4))

        banner = Table([[Paragraph(f"<b>MES DE SALIDA:  {g['mes']}</b>", normal)]],
                       colWidths=[ancho])
        banner.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#D9E1F2")),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        elementos.append(banner)
        elementos.append(Spacer(1, 2))

        cuerpo = [["ITEM", "DETALLE", "CANTIDAD"]]
        items = g["items"][:MAX_ITEMS]
        for i in range(MAX_ITEMS):
            if i < len(items):
                detalle, cantidad = items[i]
            else:
                detalle, cantidad = "", ""
            cuerpo.append([str(i + 1), Paragraph(str(detalle), chico), str(cantidad)])
        t_cuerpo = Table(
            cuerpo,
            colWidths=[ancho * 0.10, ancho * 0.74, ancho * 0.16],
            rowHeights=[0.5 * cm] + [0.46 * cm] * MAX_ITEMS,
        )
        t_cuerpo.setStyle(TableStyle([
            ("FONTSIZE", (0, 0), (-1, -1), 7.5),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3864")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("ALIGN", (0, 0), (0, -1), "CENTER"),
            ("ALIGN", (2, 0), (2, -1), "CENTER"),
            ("ALIGN", (0, 0), (-1, 0), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.black),
            ("LEFTPADDING", (1, 0), (1, -1), 4),
        ]))
        elementos.append(t_cuerpo)
        elementos.append(Spacer(1, 8))

        recepcion = [
            ["Nombre:", "", "Recinto:", ""],
            ["Rut:", "", "Fecha:", ""],
            ["Firma:", "", "", ""],
        ]
        t_rec = Table(recepcion, colWidths=[ancho * 0.13, ancho * 0.37,
                                            ancho * 0.13, ancho * 0.37])
        t_rec.setStyle(TableStyle([
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
            ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
            ("LINEBELOW", (1, 0), (1, -1), 0.5, colors.black),
            ("LINEBELOW", (3, 0), (3, 1), 0.5, colors.black),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        elementos.append(t_rec)

        if idx < len(guias) - 1:
            elementos.append(PageBreak())

    doc.build(elementos)
    buffer.seek(0)
    return buffer.getvalue()


def empaquetar_zip(archivos):
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as z:
        for nombre, datos in archivos:
            z.writestr(nombre, datos)
    buffer.seek(0)
    return buffer.getvalue()
