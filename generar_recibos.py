#!/usr/bin/env python3
"""
Generador de Recibos de Utilidades - Vencatalyst, C.A. (2026)

Extrae los datos de UTILIDADES_2026.xlsx (hoja VEN por defecto), filtra por
cédula si se especifica (o procesa todos los trabajadores), calcula y verifica
cada concepto en Bolívares según la TASA del Excel, y genera un PDF vectorial
listo para imprimir en formato Media Carta Horizontal (8.5" x 5.5") idéntico
al formato de recibo_nomina.

Uso por consola (opcional):
    python generar_recibos.py
    python generar_recibos.py --cedula 10667211
    python generar_recibos.py --cedula V-10.667.211 8841467
    python generar_recibos.py --cargos cargos.csv --salida Recibos_VEN_2026.pdf
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Callable, Optional

import openpyxl


# ---------------------------------------------------------------------------
# Modelos de datos
# ---------------------------------------------------------------------------

@dataclass
class Deduccion:
    concepto: str
    porcentaje: str            # Ej: "1%", "0,5%", "8,23%", "-"
    base_bs: Optional[Decimal] # None cuando es monto fijo (deducción extra)
    monto_bs: Decimal


@dataclass
class ReciboUtilidades:
    hoja: str                  # "VEN", "QUI" o "NMT"
    empresa: str
    rif: str
    numero: int
    nombre_raw: str
    nombre_formato: str
    cedula_num: str            # Solo dígitos, ej. "10667211"
    cedula_prefijo: str        # "V" o "E"
    cedula_formato: str        # Ej. "V- 10.667.211"
    cargo: str
    fecha_desde: str           # "01/01/2026"
    fecha_hasta: str           # "31/12/2026"
    anio_periodo: int          # 2026
    tasa: Decimal
    dias: Decimal              # 90, 60, 45, 37.5
    sueldo_mensual_bs: Decimal
    salario_diario_bs: Decimal
    utilidades_bs: Decimal
    deducciones: list[Deduccion] = field(default_factory=list)
    total_deducciones_bs: Decimal = Decimal("0.00")
    total_a_cobrar_bs: Decimal = Decimal("0.00")
    total_excel_bs: Decimal = Decimal("0.00")


# ---------------------------------------------------------------------------
# Utilidades de formato (estilo venezolano)
# ---------------------------------------------------------------------------

def redondear2(valor: Decimal) -> Decimal:
    return valor.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_bs(valor: Decimal) -> str:
    """Formatea un Decimal como 30.758,40 (puntos para miles, coma decimal)."""
    q = redondear2(valor)
    neg = q < 0
    s = f"{abs(q):,.2f}"
    s = s.replace(",", "_").replace(".", ",").replace("_", ".")
    return f"-{s}" if neg else s


def fmt_dias(dias: Decimal) -> str:
    """Formatea los días: entero si es exacto (90), o con coma decimal (37,5)."""
    d = dias.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    if d == d.to_integral_value():
        return str(int(d))
    return f"{d:.1f}".replace(".", ",")


def fmt_porcentaje(pct: Decimal) -> str:
    """Formatea porcentaje sin ceros innecesarios: 1 -> '1%', 0.5 -> '0,5%', 0.24 -> '0,24%'."""
    p = pct.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if p == p.to_integral_value():
        return f"{int(p)}%"
    s = f"{p:.2f}".rstrip("0").rstrip(".")
    return s.replace(".", ",") + "%"


def normalizar_cedula(raw: object) -> tuple[str, str, str]:
    """
    Normaliza cualquier representación de cédula (7142878, 'V15644426', 'V- 10.667.211')
    y devuelve (prefijo, solo_digitos_sin_ceros_izq, formato_visual 'V- 10.667.211').
    """
    texto = str(raw).strip().upper()
    prefijo = "E" if texto.startswith("E") else "V"
    digitos = re.sub(r"\D", "", texto).lstrip("0") or "0"
    miles = f"{int(digitos):,}".replace(",", ".")
    return prefijo, digitos, f"{prefijo}- {miles}"


def formatear_nombre(nombre_raw: str) -> str:
    """
    Convierte 'REQUENA O, DIKSON R.' -> 'Dikson R. Requena O.'
    Si no tiene coma, aplica Title Case limpio.
    """
    limpio = re.sub(r"\s+", " ", str(nombre_raw).strip())

    def title_palabras(texto: str) -> str:
        palabras = []
        for tok in texto.split(" "):
            if not tok:
                continue
            sin_punto = tok.rstrip(".")
            if len(sin_punto) == 1 and sin_punto.isalpha():
                palabras.append(sin_punto.upper() + ".")
            else:
                palabras.append(tok[0].upper() + tok[1:].lower())
        return " ".join(palabras)

    if "," in limpio:
        apellidos, nombres = [p.strip() for p in limpio.split(",", 1)]
        return f"{title_palabras(nombres)} {title_palabras(apellidos)}"
    return title_palabras(limpio)


def limpiar_concepto_extra(comentario: Optional[str]) -> str:
    """Limpia el comentario de Excel para usarlo como concepto de deducción."""
    if not comentario:
        return "Deducción Extra"
    lineas = [ln.strip() for ln in comentario.splitlines() if ln.strip()]
    texto = " ".join(lineas).rstrip(".")
    return texto or "Deducción Extra"


def cargar_cargos_csv(ruta_csv: Optional[Path]) -> dict[str, str]:
    """
    Carga opcionalmente un archivo CSV con columnas cedula,cargo (separado por ',' o ';').
    Indexa por los dígitos normalizados de la cédula.
    """
    cargos: dict[str, str] = {}
    if not ruta_csv or not ruta_csv.exists():
        return cargos

    with ruta_csv.open("r", encoding="utf-8-sig", newline="") as f:
        muestra = f.read(1024)
        f.seek(0)
        delimitador = ";" if muestra.count(";") > muestra.count(",") else ","
        reader = csv.DictReader(f, delimiter=delimitador)
        for fila in reader:
            fila_norm = {k.strip().lower(): (v or "").strip() for k, v in fila.items() if k}
            ced = fila_norm.get("cedula") or fila_norm.get("cédula") or fila_norm.get("ci")
            cargo = fila_norm.get("cargo", "")
            if ced and cargo:
                _, digitos, _ = normalizar_cedula(ced)
                cargos[digitos] = cargo
    return cargos


# ---------------------------------------------------------------------------
# Extracción y cálculo desde UTILIDADES_2026.xlsx
# ---------------------------------------------------------------------------

def extraer_recibos(
    ruta_excel: Path,
    hoja: str = "VEN",
    cedulas_filtro: Optional[list[str]] = None,
    cargos_por_cedula: Optional[dict[str, str]] = None,
) -> list[ReciboUtilidades]:
    """
    Lee el Excel de utilidades, detecta dinámicamente todas las columnas por
    encabezado, filtra por cédula si se solicita y calcula todos los montos en
    Bolívares multiplicados por la TASA de la hoja.
    """
    wb_val = openpyxl.load_workbook(ruta_excel, data_only=True)
    wb_frm = openpyxl.load_workbook(ruta_excel, data_only=False)

    if hoja not in wb_val.sheetnames:
        raise ValueError(f"La hoja '{hoja}' no existe. Disponibles: {wb_val.sheetnames}")

    ws_v = wb_val[hoja]
    ws_f = wb_frm[hoja]

    empresa = str(ws_v["B1"].value or "VENCATALYST, C.A.").strip()
    rif = str(ws_v["B2"].value or "").strip()

    # Buscar dinámicamente Desde, Hasta y TASA en las filas 1-3
    f_desde = ws_v["F2"].value
    f_hasta = ws_v["G2"].value
    tasa_val = ws_v["K2"].value
    for rr in range(1, 4):
        for cc in range(1, ws_v.max_column + 1):
            etq = str(ws_v.cell(rr, cc).value or "").strip().upper()
            if etq == "DESDE" and ws_v.cell(rr + 1, cc).value is not None:
                f_desde = ws_v.cell(rr + 1, cc).value
            elif etq == "HASTA" and ws_v.cell(rr + 1, cc).value is not None:
                f_hasta = ws_v.cell(rr + 1, cc).value
            elif etq == "TASA" and ws_v.cell(rr, cc + 1).value is not None:
                tasa_val = ws_v.cell(rr, cc + 1).value

    fecha_desde = f_desde.strftime("%d/%m/%Y") if isinstance(f_desde, datetime) else str(f_desde or "01/01/2026")
    fecha_hasta = f_hasta.strftime("%d/%m/%Y") if isinstance(f_hasta, datetime) else str(f_hasta or "31/12/2026")
    anio_periodo = f_hasta.year if isinstance(f_hasta, datetime) else 2026
    tasa = Decimal(str(tasa_val))

    # Detectar dinámicamente cada columna por su encabezado en la fila 4
    cols: dict[str, int] = {}
    for c in range(1, ws_v.max_column + 1):
        enc = re.sub(r"\s+", " ", str(ws_v.cell(4, c).value or "").strip().upper())
        if not enc:
            continue
        if enc in ("Nº", "N°", "NO", "N"):
            cols["num"] = c
        elif "NOMBRE" in enc:
            cols["nombre"] = c
        elif "CÉDULA" in enc or "CEDULA" in enc:
            cols["cedula"] = c
        elif "CARGO" in enc:
            cols["cargo"] = c
        elif "SALARIO MENSUAL" in enc:
            cols["sal_mensual"] = c
        elif "SALARIO" in enc and "DIARIO" in enc:
            cols["sal_diario"] = c
        elif enc == "UTILIDADES":
            cols["utilidades"] = c
        elif "INCES" in enc:
            cols["inces"] = c
        elif "FAOV" in enc:
            cols["faov"] = c
        elif "ISLR" in enc:
            cols["islr"] = c
        elif "EXTRA" in enc:
            cols["extras"] = c
        elif "TOTAL" in enc and "BS" in enc:
            cols["total_bs"] = c

    col_num = cols.get("num", 2)
    col_nombre = cols.get("nombre", 3)
    col_cedula = cols.get("cedula", 4)
    col_cargo = cols.get("cargo")
    col_sal_m = cols["sal_mensual"]
    col_util = cols["utilidades"]
    col_inces = cols["inces"]
    col_faov = cols["faov"]
    col_islr = cols["islr"]
    col_extras = cols["extras"]
    col_total_bs = cols["total_bs"]

    filtro_digitos: Optional[set[str]] = None
    if cedulas_filtro:
        filtro_digitos = {normalizar_cedula(c)[1] for c in cedulas_filtro}

    cargos_map = cargos_por_cedula or {}
    recibos: list[ReciboUtilidades] = []

    for r in range(5, ws_v.max_row + 1):
        num = ws_v.cell(r, col_num).value
        nombre_raw = ws_v.cell(r, col_nombre).value
        ced_raw = ws_v.cell(r, col_cedula).value

        # Saltar fila de totales o filas vacías
        if num is None or nombre_raw is None or ced_raw is None:
            continue

        prefijo, digitos, ced_formato = normalizar_cedula(ced_raw)
        if filtro_digitos is not None and digitos not in filtro_digitos:
            continue

        # Cargo desde CSV (prioridad) o desde columna CARGO/CARGOS del Excel
        cargo = cargos_map.get(digitos, "")
        if not cargo and col_cargo is not None:
            cargo = str(ws_v.cell(r, col_cargo).value or "").strip()

        sal_mensual_usd = Decimal(str(ws_v.cell(r, col_sal_m).value or 0))
        sal_diario_usd = sal_mensual_usd / Decimal("30")
        util_usd = Decimal(str(ws_v.cell(r, col_util).value or 0))
        inces_usd = Decimal(str(ws_v.cell(r, col_inces).value or 0))
        faov_usd = Decimal(str(ws_v.cell(r, col_faov).value or 0))
        islr_usd = Decimal(str(ws_v.cell(r, col_islr).value or 0))
        extra_usd = Decimal(str(ws_v.cell(r, col_extras).value or 0))
        total_excel_bs = redondear2(Decimal(str(ws_v.cell(r, col_total_bs).value or 0)))

        # Días exactos (90 para año completo; 60, 45, 37.5 para proporcionales)
        dias = (util_usd / sal_diario_usd) if sal_diario_usd > 0 else Decimal("0")

        # Conversión a Bolívares usando la TASA del Excel
        sueldo_mensual_bs = redondear2(sal_mensual_usd * tasa)
        salario_diario_bs = redondear2(sal_diario_usd * tasa)
        utilidades_bs = redondear2(util_usd * tasa)
        faov_bs = redondear2(faov_usd * tasa)
        inces_bs = redondear2(inces_usd * tasa)
        islr_bs = redondear2(islr_usd * tasa)
        extra_bs = redondear2(extra_usd * tasa)

        # Armar lista de deducciones en el mismo orden del recibo modelo
        deducciones: list[Deduccion] = []

        # 1. FAOV (1%) — detecta base real (ej. Piña: (Utilidades - Anticipo) * 1%)
        if faov_bs > 0:
            faov_base_bs = redondear2((faov_usd / Decimal("0.01")) * tasa)
            deducciones.append(
                Deduccion(
                    concepto="Fondo Ahorro Oblig. Vivienda",
                    porcentaje="1%",
                    base_bs=faov_base_bs,
                    monto_bs=faov_bs,
                )
            )

        # 2. INCES (0,5%)
        if inces_bs > 0:
            inces_base_bs = redondear2((inces_usd / Decimal("0.005")) * tasa)
            deducciones.append(
                Deduccion(
                    concepto="INCES",
                    porcentaje="0,5%",
                    base_bs=inces_base_bs,
                    monto_bs=inces_bs,
                )
            )

        # 3. ISLR (cuando aplica en el Excel)
        if islr_bs > 0:
            islr_pct = (islr_usd / util_usd) * Decimal("100") if util_usd > 0 else Decimal("0")
            deducciones.append(
                Deduccion(
                    concepto="ISLR",
                    porcentaje=fmt_porcentaje(islr_pct),
                    base_bs=utilidades_bs,
                    monto_bs=islr_bs,
                )
            )

        # 4. Deducciones Extras (usa el comentario de la celda como descripción)
        if extra_bs > 0:
            comentario = ws_f.cell(r, col_extras).comment.text if ws_f.cell(r, col_extras).comment else None
            deducciones.append(
                Deduccion(
                    concepto=limpiar_concepto_extra(comentario),
                    porcentaje="-",
                    base_bs=None,
                    monto_bs=extra_bs,
                )
            )

        total_deducciones_bs = sum((d.monto_bs for d in deducciones), Decimal("0.00"))
        total_a_cobrar_bs = utilidades_bs - total_deducciones_bs

        # Verificación matemática contra la columna TOTAL Bs. del Excel
        diferencia = abs(total_a_cobrar_bs - total_excel_bs)
        if diferencia > Decimal("0.02"):
            raise ValueError(
                f"Descuadre en {nombre_raw} ({ced_formato}): "
                f"calculado={total_a_cobrar_bs}, excel={total_excel_bs}"
            )

        recibos.append(
            ReciboUtilidades(
                hoja=hoja.upper(),
                empresa=empresa,
                rif=rif,
                numero=int(num),
                nombre_raw=str(nombre_raw).strip(),
                nombre_formato=formatear_nombre(str(nombre_raw)),
                cedula_num=digitos,
                cedula_prefijo=prefijo,
                cedula_formato=ced_formato,
                cargo=cargo,
                fecha_desde=fecha_desde,
                fecha_hasta=fecha_hasta,
                anio_periodo=anio_periodo,
                tasa=tasa,
                dias=dias,
                sueldo_mensual_bs=sueldo_mensual_bs,
                salario_diario_bs=salario_diario_bs,
                utilidades_bs=utilidades_bs,
                deducciones=deducciones,
                total_deducciones_bs=total_deducciones_bs,
                total_a_cobrar_bs=total_a_cobrar_bs,
                total_excel_bs=total_excel_bs,
            )
        )

    return recibos


# ---------------------------------------------------------------------------
# Logo SVG vectorial de Vencatalyst (idéntico al recibo modelo)
# ---------------------------------------------------------------------------

LOGO_VENCATALYST_SVG = """
<svg viewBox="0 0 280 66" xmlns="http://www.w3.org/2000/svg">
  <rect x="1.5" y="1.5" width="277" height="63" fill="#ffffff" stroke="#6e6e6e" stroke-width="2.6"/>
  <defs>
    <clipPath id="vc-circle">
      <circle cx="32.5" cy="33" r="25.2"/>
    </clipPath>
  </defs>
  <g clip-path="url(#vc-circle)">
    <circle cx="32.5" cy="33" r="25.2" fill="#737373"/>
    <path d="M 5,15.5 C 15.5,16.0 24.5,27.0 32.8,33.5 C 34.4,34.7 36.2,34.4 37.8,32.8 L 58.5,15.8 L 58.5,21.5 L 38.2,41.2 C 35.3,44.0 31.6,44.2 28.4,41.8 C 19.2,34.8 13.0,27.5 5,28.5 Z" fill="#ffffff"/>
  </g>
  <rect x="63.2" y="7.8" width="210.5" height="50.4" fill="#737373"/>
  <text x="168.5" y="44.2" text-anchor="middle"
        font-family="Segoe UI, Candara, Calibri, Arial, sans-serif"
        font-size="37.5" font-weight="600" letter-spacing="-0.3"
        fill="#ffffff">Vencatalyst</text>
</svg>
""".strip()


# ---------------------------------------------------------------------------
# Renderizado vectorial nativo a PDF con PySide6 (QPdfWriter + QPainter)
# ---------------------------------------------------------------------------

def _dibujar_logo_vencatalyst(painter, rect) -> None:
    """Dibuja el logo vectorial de Vencatalyst directamente con QPainter."""
    from PySide6.QtCore import QRectF, Qt
    from PySide6.QtGui import QColor, QFont, QPainterPath, QPen

    # Dibujar en coordenadas de punto directamente sin deformar las métricas de fuente
    painter.save()
    x0, y0, rw, rh = rect.x(), rect.y(), rect.width(), rect.height()
    sx = rw / 280.0
    sy = rh / 66.0

    # 1. Marco exterior gris con fondo blanco
    pen_frame = QPen(QColor("#6e6e6e"), 2.6 * sx)
    pen_frame.setJoinStyle(Qt.PenJoinStyle.MiterJoin)
    painter.setPen(pen_frame)
    painter.setBrush(QColor("#ffffff"))
    painter.drawRect(QRectF(x0 + 1.5 * sx, y0 + 1.5 * sy, 277.0 * sx, 63.0 * sy))

    # 2. Círculo izquierdo gris con cinta blanca estilizada en V ahusada
    painter.save()
    painter.translate(x0, y0)
    painter.scale(sx, sy)
    clip = QPainterPath()
    clip.addEllipse(QRectF(32.5 - 25.2, 33.0 - 25.2, 50.4, 50.4))
    painter.setClipPath(clip)

    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#737373"))
    painter.drawEllipse(QRectF(32.5 - 25.2, 33.0 - 25.2, 50.4, 50.4))

    ribbon = QPainterPath()
    ribbon.moveTo(5.0, 15.5)
    ribbon.cubicTo(15.5, 16.0, 24.5, 27.0, 32.8, 33.5)
    ribbon.cubicTo(34.4, 34.7, 36.2, 34.4, 37.8, 32.8)
    ribbon.lineTo(58.5, 15.8)
    ribbon.lineTo(58.5, 21.5)
    ribbon.lineTo(38.2, 41.2)
    ribbon.cubicTo(35.3, 44.0, 31.6, 44.2, 28.4, 41.8)
    ribbon.cubicTo(19.2, 34.8, 13.0, 27.5, 5.0, 28.5)
    ribbon.closeSubpath()
    painter.setBrush(QColor("#ffffff"))
    painter.drawPath(ribbon)
    painter.restore()

    # 3. Rectángulo gris derecho con tipografía Vencatalyst (en puntos reales)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#737373"))
    box = QRectF(x0 + 63.2 * sx, y0 + 7.8 * sy, 210.5 * sx, 50.4 * sy)
    painter.drawRect(box)

    font = QFont("Segoe UI")
    font.setPointSizeF(37.0 * sy * 0.96)
    font.setWeight(QFont.Weight.DemiBold)
    font.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, -0.25)
    painter.setFont(font)
    painter.setPen(QColor("#ffffff"))
    painter.drawText(
        QRectF(box.x(), box.y() - 2.0 * sy, box.width(), box.height()),
        Qt.AlignmentFlag.AlignCenter,
        "Vencatalyst",
    )

    painter.restore()


def _fuente_calibri(pt: float, bold: bool = False) -> object:
    from PySide6.QtGui import QFont

    f = QFont("Calibri")
    f.setPointSizeF(pt)
    f.setBold(bold)
    return f


HOJAS_EMPRESAS = ("NMT", "QUI", "VEN")

LOGOS_POR_HOJA: dict[str, str] = {
    "QUI": "quimica.png",
    "NMT": "trading.png",
}


def resolver_ruta_logo(hoja: str, empresa: str = "", ruta_excel: Optional[Path] = None) -> Optional[Path]:
    """
    Resuelve la ruta de la imagen de logo correspondiente a cada empresa:
      - QUI (Química Nouma)            -> docs/quimica.png
      - NMT (Nouma Trading & Logistics)-> docs/trading.png
      - VEN (Vencatalyst)              -> None (usa logo vectorial nativo)
    Busca junto al Excel, junto al ejecutable/script y dentro de los recursos embebidos de PyInstaller.
    """
    h = hoja.strip().upper()
    emp = empresa.upper()
    nombre_archivo = LOGOS_POR_HOJA.get(h)
    if not nombre_archivo:
        if "QUÍMICA" in emp or "QUIMICA" in emp:
            nombre_archivo = "quimica.png"
        elif "TRADING" in emp:
            nombre_archivo = "trading.png"
        else:
            return None

    bases: list[Path] = []
    if ruta_excel is not None:
        bases.append(ruta_excel.resolve().parent)
        bases.append(ruta_excel.resolve().parent.parent)
    if getattr(sys, "frozen", False):
        bases.append(Path(sys.executable).resolve().parent)
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            bases.append(Path(meipass))
    bases.append(Path(__file__).resolve().parent)
    bases.append(Path.cwd().resolve())

    for base in bases:
        for candidato in (base / "docs" / nombre_archivo, base / nombre_archivo):
            if candidato.exists():
                return candidato
    return None


def _dibujar_logo_imagen(painter, rect, ruta_img: Path) -> None:
    """Dibuja un logo PNG (Química Nouma / Nouma Trading) centrado y nítido dentro del área del logo."""
    from PySide6.QtCore import QRectF, Qt
    from PySide6.QtGui import QImage

    img = QImage(str(ruta_img))
    if img.isNull():
        return

    # Mantener relación de aspecto sin distorsión, centrado en el rectángulo asignado
    img_aspect = img.width() / max(1.0, float(img.height()))
    box_aspect = rect.width() / max(1.0, rect.height())

    if img_aspect >= box_aspect:
        draw_w = rect.width()
        draw_h = draw_w / img_aspect
    else:
        draw_h = rect.height()
        draw_w = draw_h * img_aspect

    dx = rect.x() + (rect.width() - draw_w) / 2.0
    dy = rect.y() + (rect.height() - draw_h) / 2.0
    destino = QRectF(dx, dy, draw_w, draw_h)

    painter.save()
    painter.setRenderHint(painter.RenderHint.SmoothPixmapTransform, True)
    painter.drawImage(destino, img)
    painter.restore()


def _dibujar_logo_empresa(
    painter,
    rect,
    recibo: ReciboUtilidades,
    ruta_excel: Optional[Path] = None,
) -> None:
    """Asigna y dibuja el logo correcto según la empresa del recibo (VEN, QUI o NMT)."""
    ruta_logo = resolver_ruta_logo(recibo.hoja, recibo.empresa, ruta_excel=ruta_excel)
    if ruta_logo is not None:
        # Los logos PNG de Química Nouma y Nouma Trading tienen altura ligeramente mayor que la caja Vencatalyst
        from PySide6.QtCore import QRectF
        ampliado = QRectF(rect.x() - 2.0, rect.y() - 3.5, rect.width() + 4.0, rect.height() + 7.0)
        _dibujar_logo_imagen(painter, ampliado, ruta_logo)
    else:
        _dibujar_logo_vencatalyst(painter, rect)


def _dibujar_recibo_en_pagina(
    painter,
    recibo: ReciboUtilidades,
    etiqueta_copia: str = "Original: Empresa",
    ruta_excel: Optional[Path] = None,
) -> None:
    """
    Dibuja un recibo individual en espacio lógico de puntos (612 x 396 pt = 8.5" x 5.5")
    con proporciones, tipografía, bordes y alineación idénticos al recibo modelo.
    """
    from PySide6.QtCore import QLineF, QRectF, Qt
    from PySide6.QtGui import QColor, QFontMetricsF, QPen

    PAGE_W = 612.0  # 8.5 in
    MARGIN_L = 48.96  # 0.68 in
    MARGIN_T = 63.36  # 0.88 in
    CONTENT_W = PAGE_W - 2.0 * MARGIN_L  # 514.08 pt

    ALIGN_L = Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
    ALIGN_C = Qt.AlignmentFlag.AlignCenter
    ALIGN_R = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter

    col_negro = QColor("#1a1a1a")
    col_texto = QColor("#262626")
    col_gris_lbl = QColor("#4d4d4d")
    col_gris_val = QColor("#595959")
    col_gris_borde = QColor("#666666")

    def draw_text_in_cell(
        rect: QRectF,
        text: str,
        font,
        color: QColor,
        align,
        pad_l: float = 0.0,
        pad_r: float = 0.0,
    ) -> None:
        if not text:
            return
        painter.setFont(font)
        painter.setPen(color)
        inner = QRectF(
            rect.x() + pad_l,
            rect.y(),
            max(1.0, rect.width() - pad_l - pad_r),
            rect.height(),
        )
        painter.drawText(inner, align | Qt.TextFlag.TextSingleLine, text)

    def fit_font_single_line(text: str, base_pt: float, max_w: float, bold: bool = False, min_pt: float = 7.0):
        pt = base_pt
        f = _fuente_calibri(pt, bold=bold)
        while pt > min_pt and QFontMetricsF(f).horizontalAdvance(text) > max_w:
            pt -= 0.25
            f = _fuente_calibri(pt, bold=bold)
        return f

    # ===================================================================
    # 1. ENCABEZADO (Logo + Tabla Trabajador + Tabla Fechas / Periodo)
    # ===================================================================
    hdr_row_h = 15.2
    hdr_total_h = hdr_row_h * 3.0  # 45.6 pt

    # 1a. Logo de la empresa (Vencatalyst vectorial, o PNG de Química Nouma / Nouma Trading)
    logo_x = MARGIN_L + CONTENT_W * 0.018
    logo_w = CONTENT_W * 0.318
    logo_h = logo_w * (66.0 / 280.0)
    logo_y = MARGIN_T + (hdr_total_h - logo_h) / 2.0
    _dibujar_logo_empresa(painter, QRectF(logo_x, logo_y, logo_w, logo_h), recibo, ruta_excel=ruta_excel)

    # 1b. Tabla Trabajador(a) / C.I. Nro. / Cargo
    wt_x = logo_x + logo_w + CONTENT_W * 0.018
    wt_w = CONTENT_W * 0.346
    wt_lbl_w = wt_w * 0.32
    wt_val_w = wt_w * 0.68

    pen_wt = QPen(col_texto, 0.6)
    painter.setPen(pen_wt)
    painter.setBrush(Qt.BrushStyle.NoBrush)

    wt_rows = [
        ("Trabajador(a)", recibo.nombre_formato),
        ("C.I. Nro.", recibo.cedula_formato),
        ("Cargo", recibo.cargo),
    ]
    for i, (etq, val) in enumerate(wt_rows):
        ry = MARGIN_T + i * hdr_row_h
        r_lbl = QRectF(wt_x, ry, wt_lbl_w, hdr_row_h)
        r_val = QRectF(wt_x + wt_lbl_w, ry, wt_val_w, hdr_row_h)
        painter.setPen(pen_wt)
        painter.drawRect(r_lbl)
        painter.drawRect(r_val)
        draw_text_in_cell(r_lbl, etq, _fuente_calibri(9.2, bold=True), col_negro, ALIGN_L, pad_l=4.5)
        f_val = fit_font_single_line(val, 9.2, wt_val_w - 6.0, bold=False, min_pt=7.2)
        draw_text_in_cell(r_val, val, f_val, col_texto, ALIGN_C, pad_l=3.0, pad_r=3.0)

    # 1c. Tabla Fecha desde / Fecha hasta + Periodo Utilidades
    dt_w = CONTENT_W * 0.244
    dt_x = MARGIN_L + CONTENT_W - dt_w
    dt_lbl_w = dt_w * 0.49
    dt_val_w = dt_w * 0.51
    pen_dt = QPen(col_gris_borde, 0.6)

    dt_rows = [
        ("Fecha desde", recibo.fecha_desde),
        ("Fecha hasta", recibo.fecha_hasta),
    ]
    for i, (etq, val) in enumerate(dt_rows):
        ry = MARGIN_T + i * hdr_row_h
        r_lbl = QRectF(dt_x, ry, dt_lbl_w, hdr_row_h)
        r_val = QRectF(dt_x + dt_lbl_w, ry, dt_val_w, hdr_row_h)
        painter.setPen(pen_dt)
        painter.drawRect(r_lbl)
        painter.drawRect(r_val)
        draw_text_in_cell(r_lbl, etq, _fuente_calibri(9.0, bold=True), col_gris_lbl, ALIGN_L, pad_l=4.0)
        draw_text_in_cell(r_val, val, _fuente_calibri(9.0, bold=False), col_gris_val, ALIGN_C)

    r_periodo = QRectF(dt_x, MARGIN_T + 2.0 * hdr_row_h + 1.5, dt_w, hdr_row_h)
    draw_text_in_cell(
        r_periodo,
        f"Periodo Utilidades {recibo.anio_periodo}",
        _fuente_calibri(9.0, bold=False),
        col_gris_val,
        ALIGN_C,
    )

    # ===================================================================
    # 2. TABLA PRINCIPAL (ASIGNACIONES | DEDUCCIONES)
    # ===================================================================
    tbl_y = MARGIN_T + hdr_total_h + 12.24  # ~0.17 in de separación
    col_pcts = [0.176, 0.052, 0.128, 0.116, 0.236, 0.059, 0.113, 0.120]
    col_ws = [CONTENT_W * p for p in col_pcts]
    col_xs = [MARGIN_L]
    for w in col_ws:
        col_xs.append(col_xs[-1] + w)
    # col_xs[4] es exactamente la línea divisoria central (47.2%)
    x_mid = col_xs[4]
    x_right = col_xs[8]

    h_hdr = 16.0
    h_data = 14.0
    h_tot = 15.2
    h_bot = 15.6

    y_hdr = tbl_y
    y_data0 = y_hdr + h_hdr
    y_tot = y_data0 + 5.0 * h_data
    y_bot = y_tot + h_tot
    y_end = y_bot + h_bot

    pen_outer = QPen(col_negro, 0.75)
    pen_grid = QPen(col_negro, 0.55)

    # 2a. Encabezados de la tabla
    hdr_cells = [
        (col_xs[0], col_xs[3] - col_xs[0], "ASIGNACIONES"),
        (col_xs[3], col_xs[4] - col_xs[3], "MONTO Bs."),
        (col_xs[4], col_xs[7] - col_xs[4], "DEDUCCIONES"),
        (col_xs[7], col_xs[8] - col_xs[7], "MONTO Bs."),
    ]
    for cx, cw, txt in hdr_cells:
        draw_text_in_cell(QRectF(cx, y_hdr, cw, h_hdr), txt, _fuente_calibri(9.0, bold=True), col_negro, ALIGN_C)

    # 2b. 5 filas de datos
    f_body = _fuente_calibri(9.0, bold=False)
    for i in range(5):
        ry = y_data0 + i * h_data

        # Izquierda: Asignaciones
        if i == 0:
            a_con = "Utilidades"
            a_dias = fmt_dias(recibo.dias)
            a_diar = fmt_bs(recibo.salario_diario_bs)
            a_mnt = fmt_bs(recibo.utilidades_bs)
        else:
            a_con, a_dias, a_diar, a_mnt = "-", "-", "", ""

        draw_text_in_cell(QRectF(col_xs[0], ry, col_ws[0], h_data), a_con, f_body, col_texto, ALIGN_L, pad_l=3.0)
        draw_text_in_cell(QRectF(col_xs[1], ry, col_ws[1], h_data), a_dias, f_body, col_texto, ALIGN_C)
        f_diar = fit_font_single_line(a_diar, 9.0, col_ws[2] - 6.0, bold=False, min_pt=7.2) if a_diar else f_body
        f_amnt = fit_font_single_line(a_mnt, 9.0, col_ws[3] - 6.5, bold=False, min_pt=7.2) if a_mnt else f_body
        draw_text_in_cell(QRectF(col_xs[2], ry, col_ws[2], h_data), a_diar, f_diar, col_texto, ALIGN_R, pad_r=4.0)
        draw_text_in_cell(QRectF(col_xs[3], ry, col_ws[3], h_data), a_mnt, f_amnt, col_texto, ALIGN_R, pad_r=4.5)

        # Derecha: Deducciones
        if i < len(recibo.deducciones):
            ded = recibo.deducciones[i]
            d_con = ded.concepto
            d_pct = ded.porcentaje
            d_base = fmt_bs(ded.base_bs) if ded.base_bs is not None else ""
            d_mnt = fmt_bs(ded.monto_bs)
            f_dcon = fit_font_single_line(d_con, 8.5, col_ws[4] - 6.0, bold=False, min_pt=7.0)
        else:
            d_con, d_pct, d_base, d_mnt = "-", "-", "", ""
            f_dcon = _fuente_calibri(8.5, bold=False)

        f_dbase = fit_font_single_line(d_base, 9.0, col_ws[6] - 6.0, bold=False, min_pt=7.2) if d_base else f_body
        f_dmnt = fit_font_single_line(d_mnt, 9.0, col_ws[7] - 6.0, bold=False, min_pt=7.2) if d_mnt else f_body
        draw_text_in_cell(QRectF(col_xs[4], ry, col_ws[4], h_data), d_con, f_dcon, col_texto, ALIGN_L, pad_l=4.0)
        draw_text_in_cell(QRectF(col_xs[5], ry, col_ws[5], h_data), d_pct, f_body, col_texto, ALIGN_C)
        draw_text_in_cell(QRectF(col_xs[6], ry, col_ws[6], h_data), d_base, f_dbase, col_texto, ALIGN_R, pad_r=4.0)
        draw_text_in_cell(QRectF(col_xs[7], ry, col_ws[7], h_data), d_mnt, f_dmnt, col_texto, ALIGN_R, pad_r=4.0)

    # 2c. Fila TOTAL DE ASIGNACIONES / TOTAL DE DEDUCCIONES
    f_tot_lbl = _fuente_calibri(8.9, bold=True)
    txt_util = fmt_bs(recibo.utilidades_bs)
    txt_tded = fmt_bs(recibo.total_deducciones_bs)
    txt_suel = fmt_bs(recibo.sueldo_mensual_bs)
    txt_neto = fmt_bs(recibo.total_a_cobrar_bs)

    draw_text_in_cell(
        QRectF(col_xs[0], y_tot, col_xs[3] - col_xs[0], h_tot),
        "TOTAL DE ASIGNACIONES Bs.",
        f_tot_lbl,
        col_negro,
        ALIGN_R,
        pad_r=4.5,
    )
    draw_text_in_cell(
        QRectF(col_xs[3], y_tot, col_ws[3], h_tot),
        txt_util,
        fit_font_single_line(txt_util, 9.0, col_ws[3] - 6.5, bold=False, min_pt=7.2),
        col_texto,
        ALIGN_R,
        pad_r=4.5,
    )
    draw_text_in_cell(
        QRectF(col_xs[4], y_tot, col_xs[7] - col_xs[4], h_tot),
        "TOTAL DE DEDUCCIONES Bs.",
        f_tot_lbl,
        col_negro,
        ALIGN_R,
        pad_r=4.5,
    )
    draw_text_in_cell(
        QRectF(col_xs[7], y_tot, col_ws[7], h_tot),
        txt_tded,
        fit_font_single_line(txt_tded, 9.0, col_ws[7] - 6.0, bold=False, min_pt=7.2),
        col_texto,
        ALIGN_R,
        pad_r=4.0,
    )

    # 2d. Fila inferior: SUELDO MENSUAL Bs. | TOTAL A COBRAR Bs.
    draw_text_in_cell(
        QRectF(col_xs[0], y_bot, col_xs[2] - col_xs[0], h_bot),
        "SUELDO MENSUAL Bs.",
        f_tot_lbl,
        col_negro,
        ALIGN_R,
        pad_r=5.0,
    )
    draw_text_in_cell(
        QRectF(col_xs[2], y_bot, col_ws[2], h_bot),
        txt_suel,
        fit_font_single_line(txt_suel, 9.0, col_ws[2] - 6.0, bold=False, min_pt=7.2),
        col_texto,
        ALIGN_R,
        pad_r=4.0,
    )
    draw_text_in_cell(
        QRectF(col_xs[4], y_bot, col_xs[7] - col_xs[4], h_bot),
        "TOTAL A COBRAR Bs.",
        f_tot_lbl,
        col_negro,
        ALIGN_R,
        pad_r=4.5,
    )
    draw_text_in_cell(
        QRectF(col_xs[7], y_bot, col_ws[7], h_bot),
        txt_neto,
        fit_font_single_line(txt_neto, 9.2, col_ws[7] - 6.0, bold=True, min_pt=7.2),
        QColor("#111111"),
        ALIGN_R,
        pad_r=4.0,
    )

    # 2e. Bordes y líneas de cuadrícula de la tabla principal
    # Líneas horizontales internas
    painter.setPen(pen_outer)
    painter.drawLine(QLineF(MARGIN_L, y_data0, x_right, y_data0))
    painter.drawLine(QLineF(MARGIN_L, y_tot, x_right, y_tot))
    painter.drawLine(QLineF(MARGIN_L, y_bot, x_right, y_bot))

    painter.setPen(pen_grid)
    for i in range(1, 5):
        ry = y_data0 + i * h_data
        painter.drawLine(QLineF(MARGIN_L, ry, x_right, ry))

    # Líneas verticales internas
    # Cols 1, 2 (solo en las 5 filas de datos)
    painter.drawLine(QLineF(col_xs[1], y_data0, col_xs[1], y_tot))
    painter.drawLine(QLineF(col_xs[2], y_data0, col_xs[2], y_tot))
    # Col 3 (desde encabezado hasta fin de TOTAL DE ASIGNACIONES — sin dividir fila SUELDO MENSUAL)
    painter.drawLine(QLineF(col_xs[3], y_hdr, col_xs[3], y_bot))
    # Cols 5, 6 (solo en las 5 filas de datos)
    painter.drawLine(QLineF(col_xs[5], y_data0, col_xs[5], y_tot))
    painter.drawLine(QLineF(col_xs[6], y_data0, col_xs[6], y_tot))
    # Col 7 (desde encabezado hasta el fondo de TOTAL A COBRAR)
    painter.drawLine(QLineF(col_xs[7], y_hdr, col_xs[7], y_end))

    # Doble línea vertical central (desde encabezado hasta fin de fila TOTALES)
    gap_half = 0.85
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#ffffff"))
    painter.drawRect(QRectF(x_mid - gap_half, y_hdr + 0.4, gap_half * 2.0, (y_bot - y_hdr) - 0.8))
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.setPen(pen_grid)
    painter.drawLine(QLineF(x_mid - gap_half, y_hdr, x_mid - gap_half, y_bot))
    painter.drawLine(QLineF(x_mid + gap_half, y_hdr, x_mid + gap_half, y_bot))

    # Línea vertical simple central en la última fila (SUELDO MENSUAL | TOTAL A COBRAR)
    painter.setPen(pen_outer)
    painter.drawLine(QLineF(x_mid, y_bot, x_mid, y_end))

    # Marco exterior de toda la tabla
    painter.setPen(pen_outer)
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.drawRect(QRectF(MARGIN_L, y_hdr, CONTENT_W, y_end - y_hdr))

    # ===================================================================
    # 3. PIE DE PÁGINA Y BLOQUE DE FIRMA
    # ===================================================================
    right_w = x_right - x_mid

    y_pago = y_end + 3.0
    draw_text_in_cell(
        QRectF(x_mid, y_pago, right_w, 13.0),
        "Forma de Pago: Transferencia Cuenta Bancaria",
        _fuente_calibri(9.0, bold=False),
        col_texto,
        ALIGN_C,
    )

    y_recibi = y_pago + 34.0
    draw_text_in_cell(
        QRectF(x_mid, y_recibi, right_w, 13.0),
        "Recibí Conforme",
        _fuente_calibri(9.0, bold=False),
        col_texto,
        ALIGN_C,
    )

    # Línea de firma abarcando toda la mitad DEDUCCIONES (desde línea central hasta borde derecho)
    y_linea = y_recibi + 42.0
    painter.setPen(QPen(col_texto, 0.65))
    painter.drawLine(QLineF(x_mid, y_linea, x_right, y_linea))

    y_fnom = y_linea + 3.0
    draw_text_in_cell(
        QRectF(x_mid, y_fnom, right_w, 12.0),
        recibo.nombre_formato,
        _fuente_calibri(9.0, bold=True),
        col_negro,
        ALIGN_C,
    )

    y_fci = y_fnom + 11.5
    draw_text_in_cell(
        QRectF(x_mid, y_fci, right_w, 12.0),
        recibo.cedula_formato,
        _fuente_calibri(8.9, bold=False),
        col_texto,
        ALIGN_C,
    )

    # Etiqueta inferior izquierda (Original: Empresa / Copia: Trabajador) alineada con la C.I.
    draw_text_in_cell(
        QRectF(MARGIN_L + 4.0, y_fci, 180.0, 12.0),
        etiqueta_copia,
        _fuente_calibri(8.8, bold=False),
        QColor("#3d3d3d"),
        ALIGN_L,
    )


def generar_pdf_recibos(
    recibos: list[ReciboUtilidades],
    ruta_pdf: Path,
    progreso_cb: Optional[Callable[[int, int, ReciboUtilidades], None]] = None,
    ruta_excel: Optional[Path] = None,
) -> None:
    """
    Genera un PDF vectorial nativo en tamaño Carta Vertical (8.5" x 11") con
    2 recibos por hoja para cada trabajador:
      - Mitad superior: Original: Empresa
      - Mitad inferior: Copia: Trabajador
    """
    from PySide6.QtCore import QLineF, QMarginsF, Qt
    from PySide6.QtGui import QColor, QGuiApplication, QPageLayout, QPageSize, QPainter, QPdfWriter, QPen

    app_creada = False
    if QGuiApplication.instance() is None:
        _app = QGuiApplication(sys.argv[:1])
        app_creada = True

    # 72 DPI en QPdfWriter equivale al espacio vectorial nativo de PDF (1 unidad = 1 punto exacto)
    DPI = 72
    HALF_LETTER_H = 396.0  # 5.5 in (mitad exacta de Carta 11" = 792 pt)
    PAGE_W = 612.0         # 8.5 in

    ruta_pdf.parent.mkdir(parents=True, exist_ok=True)
    writer = QPdfWriter(str(ruta_pdf.resolve()))
    titulo_emp = recibos[0].empresa if recibos else "Grupo Nouma"
    writer.setTitle(f"Recibos de Utilidades 2026 - {titulo_emp}")
    writer.setCreator("Generador de Recibos Grupo Nouma")
    writer.setResolution(DPI)

    tamano = QPageSize(QPageSize.PageSizeId.Letter)
    layout = QPageLayout(
        tamano,
        QPageLayout.Orientation.Portrait,  # 8.5" x 11.0"
        QMarginsF(0, 0, 0, 0),
        QPageLayout.Unit.Inch,
    )
    writer.setPageLayout(layout)

    painter = QPainter()
    if not painter.begin(writer):
        raise RuntimeError(f"No se pudo abrir el archivo PDF para escritura: {ruta_pdf}")

    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)

        pen_corte = QPen(QColor("#c8c8c8"), 0.5, Qt.PenStyle.DashLine)
        pen_corte.setDashPattern([4.0, 4.0])

        total = len(recibos)
        for idx, recibo in enumerate(recibos):
            if idx > 0:
                writer.newPage()

            # Mitad superior: Original: Empresa (0 .. 396 pt)
            painter.save()
            _dibujar_recibo_en_pagina(
                painter, recibo, etiqueta_copia="Original: Empresa", ruta_excel=ruta_excel
            )
            painter.restore()

            # Línea guía discreta de corte en el centro exacto de la hoja Carta (y = 396 pt)
            painter.save()
            painter.setPen(pen_corte)
            painter.drawLine(QLineF(24.0, HALF_LETTER_H, PAGE_W - 24.0, HALF_LETTER_H))
            painter.restore()

            # Mitad inferior: Copia: Trabajador (396 .. 792 pt)
            painter.save()
            painter.translate(0.0, HALF_LETTER_H)
            _dibujar_recibo_en_pagina(
                painter, recibo, etiqueta_copia="Copia: Trabajador", ruta_excel=ruta_excel
            )
            painter.restore()

            if progreso_cb is not None:
                progreso_cb(idx + 1, total, recibo)
    finally:
        painter.end()
        if app_creada:
            del _app


# ---------------------------------------------------------------------------
# CLI principal
# ---------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(
        description="Genera recibos de utilidades en PDF desde UTILIDADES_2026.xlsx (NMT, QUI y VEN)."
    )
    parser.add_argument(
        "--excel",
        type=Path,
        default=Path("docs/UTILIDADES_2026.xlsx"),
        help="Ruta al archivo Excel de utilidades (por defecto: docs/UTILIDADES_2026.xlsx).",
    )
    parser.add_argument(
        "--hoja",
        default="TODAS",
        help="Hoja a procesar: TODAS (genera NMT, QUI y VEN), NMT, QUI o VEN (por defecto: TODAS).",
    )
    parser.add_argument(
        "--cedula",
        nargs="+",
        default=None,
        help="Filtrar por una o más cédulas (ej. --cedula 10667211 V-8.841.467).",
    )
    parser.add_argument(
        "--cargos",
        type=Path,
        default=None,
        help="CSV opcional con columnas cedula,cargo para sobrescribir el campo Cargo.",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=None,
        help="Ruta del PDF de salida (solo cuando se procesa una sola hoja o filtro por cédula).",
    )
    args = parser.parse_args()

    if not args.excel.exists():
        print(f"ERROR: No se encontró el archivo Excel: {args.excel}", file=sys.stderr)
        return 1

    cargos = cargar_cargos_csv(args.cargos)
    hoja_arg = args.hoja.strip().upper()
    hojas = list(HOJAS_EMPRESAS) if hoja_arg == "TODAS" else [hoja_arg]

    total_generados = 0
    for hoja in hojas:
        recibos = extraer_recibos(
            ruta_excel=args.excel,
            hoja=hoja,
            cedulas_filtro=args.cedula,
            cargos_por_cedula=cargos,
        )
        if not recibos:
            continue

        total_generados += len(recibos)
        anio = recibos[0].anio_periodo
        ruta_salida = (
            args.salida
            if (args.salida is not None and len(hojas) == 1)
            else Path(f"Recibos_Utilidades_{anio}_{hoja}.pdf")
        )
        generar_pdf_recibos(recibos, ruta_salida, ruta_excel=args.excel)

        print(f"\nPDF generado correctamente: {ruta_salida.resolve()}")
        print(
            f"Empresa: {recibos[0].empresa} ({recibos[0].rif}) | Hoja: {hoja} | "
            f"Tasa: {fmt_bs(recibos[0].tasa)} Bs./$ | Recibos: {len(recibos)}"
        )
        print("-" * 100)
        for r in recibos:
            extras = ", ".join(f"{d.concepto}: {fmt_bs(d.monto_bs)}" for d in r.deducciones) or "Sin deducciones"
            print(
                f"  #{r.numero:02d} | {r.cedula_formato:14} | {r.nombre_formato:32} | "
                f"{fmt_dias(r.dias):>4}d | Util: {fmt_bs(r.utilidades_bs):>12} | "
                f"Ded: {fmt_bs(r.total_deducciones_bs):>10} | Neto: {fmt_bs(r.total_a_cobrar_bs):>12} Bs."
            )
            print(f"       Cargo: {r.cargo or '-'} | Deducciones -> {extras}")

    if total_generados == 0:
        print("No se encontraron trabajadores que coincidan con el filtro especificado.", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
