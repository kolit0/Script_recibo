#!/usr/bin/env python3
"""
Aplicación de escritorio — Generador de Recibos de Utilidades (Grupo Nouma)

Genera automáticamente los recibos de utilidades listos para imprimir en tamaño
Carta (2 recibos por hoja: Original: Empresa / Copia: Trabajador) para las tres
empresas del Excel (NMT, QUI y VEN), asignando el logo oficial a cada empresa.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import traceback
from pathlib import Path
from typing import Optional

from PySide6.QtCore import QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QFont, QIcon, QPainter, QPainterPath, QPen, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from generar_recibos import (
    HOJAS_EMPRESAS,
    ReciboUtilidades,
    extraer_recibos,
    fmt_bs,
    fmt_dias,
    generar_pdf_recibos,
)


OPCIONES_EMPRESA: list[tuple[str, str]] = [
    ("Todas las empresas (NMT, QUI y VEN — 3 PDFs)", "TODAS"),
    ("NOUMA TRADING & LOGISTICS, C.A. (NMT)", "NMT"),
    ("QUÍMICA NOUMA, C.A. (QUI)", "QUI"),
    ("VENCATALYST, C.A. (VEN)", "VEN"),
]


def obtener_directorio_base() -> Path:
    """Devuelve la carpeta donde reside el ejecutable (.exe) o el script."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def detectar_excel_predeterminado(base: Path) -> Optional[Path]:
    """Busca automáticamente el archivo UTILIDADES_2026.xlsx (o similar) junto al ejecutable."""
    candidatos = [
        base / "docs" / "UTILIDADES_2026.xlsx",
        base / "UTILIDADES_2026.xlsx",
    ]
    for ruta in candidatos:
        if ruta.exists():
            return ruta

    for carpeta in (base / "docs", base):
        if carpeta.is_dir():
            for archivo in sorted(carpeta.glob("*.xlsx")):
                if not archivo.name.startswith("~$") and "UTILIDAD" in archivo.name.upper():
                    return archivo
    return None


def crear_icono_app(tamano: int = 64) -> QIcon:
    """Crea un ícono corporativo limpio en memoria para la ventana."""
    pix = QPixmap(tamano, tamano)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)

    s = tamano / 64.0
    p.scale(s, s)

    clip = QPainterPath()
    clip.addEllipse(QRectF(4, 4, 56, 56))
    p.setClipPath(clip)

    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor("#334155"))
    p.drawEllipse(QRectF(4, 4, 56, 56))

    ribbon = QPainterPath()
    ribbon.moveTo(2.0, 18.0)
    ribbon.cubicTo(14.0, 18.5, 23.5, 30.0, 32.5, 37.5)
    ribbon.cubicTo(34.2, 38.8, 36.2, 38.5, 38.0, 36.8)
    ribbon.lineTo(60.0, 18.0)
    ribbon.lineTo(60.0, 24.5)
    ribbon.lineTo(38.5, 46.0)
    ribbon.cubicTo(35.3, 49.0, 31.2, 49.2, 27.8, 46.5)
    ribbon.cubicTo(17.5, 38.8, 11.0, 31.0, 2.0, 32.0)
    ribbon.closeSubpath()
    p.setBrush(QColor("#ffffff"))
    p.drawPath(ribbon)

    p.end()
    return QIcon(pix)


class VentanaRecibos(QWidget):
    """Ventana principal intuitiva para generar e imprimir los recibos de todas las empresas."""

    def __init__(self, auto_close_test: bool = False) -> None:
        super().__init__()
        self.base_dir = obtener_directorio_base()
        self.ruta_excel: Optional[Path] = detectar_excel_predeterminado(self.base_dir)
        self.pdfs_generados: dict[str, Path] = {}
        self.auto_close_test = auto_close_test
        self._generando = False

        self.setWindowTitle("Recibos de Utilidades — Grupo Nouma (NMT / QUI / VEN)")
        self.setWindowIcon(crear_icono_app(64))
        self.setMinimumSize(680, 610)
        self.resize(700, 630)

        self._construir_interfaz()
        self._aplicar_estilos()

        # Iniciar automáticamente la generación al abrir si se detectó el Excel
        if self.ruta_excel and self.ruta_excel.exists():
            self.lbl_estado.setText("Iniciando generación automática de recibos...")
            QTimer.singleShot(250, self.ejecutar_generacion)
        else:
            self._mostrar_estado(
                "No se encontró automáticamente UTILIDADES_2026.xlsx. "
                "Haz clic en 'Seleccionar Excel...' para elegir el archivo.",
                tipo="aviso",
            )

    def _construir_interfaz(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(20, 18, 20, 18)
        raiz.setSpacing(12)

        # --- Encabezado ---
        titulos = QVBoxLayout()
        titulos.setSpacing(2)
        lbl_titulo = QLabel("Generador de Recibos de Utilidades — Grupo Nouma")
        lbl_titulo.setObjectName("tituloPrincipal")
        lbl_sub = QLabel(
            "Tamaño Carta (2 recibos por hoja: Original / Copia)  •  "
            "Nouma Trading (NMT)  |  Química Nouma (QUI)  |  Vencatalyst (VEN)"
        )
        lbl_sub.setObjectName("subtitulo")
        titulos.addWidget(lbl_titulo)
        titulos.addWidget(lbl_sub)
        raiz.addLayout(titulos)

        sep = QFrame()
        sep.setFrameShape(QFrame.Shape.HLine)
        sep.setObjectName("separador")
        raiz.addWidget(sep)

        # --- Tarjeta de estado y progreso ---
        self.panel_estado = QFrame()
        self.panel_estado.setObjectName("panelEstado")
        lay_est = QVBoxLayout(self.panel_estado)
        lay_est.setContentsMargins(14, 12, 14, 12)
        lay_est.setSpacing(7)

        self.lbl_estado = QLabel("Preparando...")
        self.lbl_estado.setObjectName("lblEstado")
        self.lbl_estado.setWordWrap(True)

        self.lbl_detalle = QLabel("")
        self.lbl_detalle.setObjectName("lblDetalle")
        self.lbl_detalle.setWordWrap(True)

        self.barra = QProgressBar()
        self.barra.setRange(0, 100)
        self.barra.setValue(0)
        self.barra.setTextVisible(True)
        self.barra.setFixedHeight(22)

        lay_est.addWidget(self.lbl_estado)
        lay_est.addWidget(self.lbl_detalle)
        lay_est.addWidget(self.barra)
        raiz.addWidget(self.panel_estado)

        # --- Lista de recibos procesados ---
        lbl_lista = QLabel("Detalle de recibos generados:")
        lbl_lista.setObjectName("lblSeccion")
        raiz.addWidget(lbl_lista)

        self.lista_recibos = QListWidget()
        self.lista_recibos.setObjectName("listaRecibos")
        self.lista_recibos.setAlternatingRowColors(True)
        raiz.addWidget(self.lista_recibos, 1)

        # --- Controles de Empresa, archivo Excel y filtro opcional por cédula ---
        caja_opc = QFrame()
        caja_opc.setObjectName("panelOpciones")
        lay_opc = QVBoxLayout(caja_opc)
        lay_opc.setContentsMargins(12, 10, 12, 10)
        lay_opc.setSpacing(8)

        fila_emp = QHBoxLayout()
        fila_emp.setSpacing(8)
        lbl_emp = QLabel("Empresa:")
        lbl_emp.setFixedWidth(96)
        self.cmb_empresa = QComboBox()
        for etiqueta, codigo in OPCIONES_EMPRESA:
            self.cmb_empresa.addItem(etiqueta, codigo)
        fila_emp.addWidget(lbl_emp)
        fila_emp.addWidget(self.cmb_empresa, 1)
        lay_opc.addLayout(fila_emp)

        fila_xl = QHBoxLayout()
        fila_xl.setSpacing(8)
        lbl_xl = QLabel("Archivo Excel:")
        lbl_xl.setFixedWidth(96)
        self.txt_excel = QLineEdit(str(self.ruta_excel) if self.ruta_excel else "")
        self.txt_excel.setReadOnly(True)
        self.txt_excel.setPlaceholderText("Selecciona el archivo UTILIDADES_2026.xlsx...")
        self.btn_elegir_excel = QPushButton("Seleccionar Excel...")
        self.btn_elegir_excel.clicked.connect(self.seleccionar_excel)
        fila_xl.addWidget(lbl_xl)
        fila_xl.addWidget(self.txt_excel, 1)
        fila_xl.addWidget(self.btn_elegir_excel)
        lay_opc.addLayout(fila_xl)

        fila_ced = QHBoxLayout()
        fila_ced.setSpacing(8)
        lbl_ced = QLabel("Filtrar Cédula:")
        lbl_ced.setFixedWidth(96)
        self.txt_cedula = QLineEdit()
        self.txt_cedula.setPlaceholderText("Opcional: ej. 10667211, 15644426 (dejar vacío para generar TODOS)")
        self.txt_cedula.returnPressed.connect(self.ejecutar_generacion)
        fila_ced.addWidget(lbl_ced)
        fila_ced.addWidget(self.txt_cedula, 1)
        lay_opc.addLayout(fila_ced)

        raiz.addWidget(caja_opc)

        # --- Botones de acción ---
        botones = QHBoxLayout()
        botones.setSpacing(8)

        self.btn_generar = QPushButton("Generar Recibos PDF")
        self.btn_generar.setMinimumHeight(36)
        self.btn_generar.clicked.connect(self.ejecutar_generacion)

        self.btn_abrir_carpeta = QPushButton("Abrir Carpeta")
        self.btn_abrir_carpeta.setMinimumHeight(36)
        self.btn_abrir_carpeta.setEnabled(False)
        self.btn_abrir_carpeta.clicked.connect(self.abrir_carpeta)

        # Botones directos para abrir cada PDF generado
        self.lay_botones_pdf = QHBoxLayout()
        self.lay_botones_pdf.setSpacing(6)

        botones.addWidget(self.btn_generar)
        botones.addStretch(1)
        botones.addWidget(self.btn_abrir_carpeta)
        botones.addLayout(self.lay_botones_pdf)
        raiz.addLayout(botones)

    def _limpiar_botones_pdf(self) -> None:
        while self.lay_botones_pdf.count():
            item = self.lay_botones_pdf.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()

    def _actualizar_botones_pdf(self) -> None:
        self._limpiar_botones_pdf()
        if not self.pdfs_generados:
            return
        if len(self.pdfs_generados) == 1:
            hoja, ruta = next(iter(self.pdfs_generados.items()))
            btn = QPushButton(f"Abrir PDF {hoja} para Imprimir")
            btn.setObjectName("btnPrimario")
            btn.setMinimumHeight(36)
            btn.clicked.connect(lambda _=False, r=ruta: self._abrir_ruta(r))
            self.lay_botones_pdf.addWidget(btn)
        else:
            for hoja in HOJAS_EMPRESAS:
                ruta = self.pdfs_generados.get(hoja)
                if ruta is None:
                    continue
                btn = QPushButton(f"Abrir {hoja}")
                btn.setObjectName("btnPrimario")
                btn.setMinimumHeight(36)
                btn.setToolTip(str(ruta))
                btn.clicked.connect(lambda _=False, r=ruta: self._abrir_ruta(r))
                self.lay_botones_pdf.addWidget(btn)

    def _aplicar_estilos(self) -> None:
        self.setStyleSheet("""
            QWidget {
                background-color: #f6f7f9;
                color: #1f2429;
                font-family: 'Segoe UI', 'Calibri', Arial, sans-serif;
                font-size: 9.5pt;
            }
            #tituloPrincipal {
                font-size: 13.5pt;
                font-weight: 700;
                color: #1a1f24;
            }
            #subtitulo {
                font-size: 8.8pt;
                color: #5c6570;
            }
            #separador {
                color: #d8dde3;
                background-color: #d8dde3;
                max-height: 1px;
            }
            #panelEstado {
                background-color: #ffffff;
                border: 1px solid #d5dbe2;
                border-radius: 8px;
            }
            #panelEstado[estado="ok"] {
                background-color: #edf7f0;
                border: 1px solid #86c79a;
            }
            #panelEstado[estado="error"] {
                background-color: #fdf1f0;
                border: 1px solid #e09a94;
            }
            #panelEstado[estado="aviso"] {
                background-color: #fff9eb;
                border: 1px solid #e6c677;
            }
            #lblEstado {
                font-size: 10.5pt;
                font-weight: 700;
                color: #1e293b;
                background: transparent;
            }
            #lblDetalle {
                font-size: 8.7pt;
                color: #4b5563;
                background: transparent;
            }
            #lblSeccion {
                font-weight: 600;
                color: #374151;
            }
            QProgressBar {
                border: 1px solid #cbd5e1;
                border-radius: 5px;
                background-color: #eef1f5;
                text-align: center;
                font-weight: 700;
                color: #ffffff;
            }
            QProgressBar::chunk {
                background-color: #2f6f44;
                border-radius: 4px;
            }
            #listaRecibos {
                background-color: #ffffff;
                border: 1px solid #d5dbe2;
                border-radius: 6px;
                font-family: 'Consolas', 'Cascadia Mono', 'Courier New', monospace;
                font-size: 8.5pt;
                padding: 4px;
            }
            #listaRecibos::item {
                padding: 2px 4px;
            }
            #panelOpciones {
                background-color: #ffffff;
                border: 1px solid #d5dbe2;
                border-radius: 8px;
            }
            #panelOpciones QLabel {
                background: transparent;
                color: #374151;
                font-weight: 600;
            }
            QLineEdit, QComboBox {
                background-color: #ffffff;
                border: 1px solid #cbd5e1;
                border-radius: 5px;
                padding: 5px 8px;
            }
            QLineEdit:read-only {
                background-color: #f3f4f6;
                color: #374151;
            }
            QPushButton {
                border: 1px solid #cbd5e1;
                border-radius: 6px;
                background-color: #ffffff;
                padding: 6px 12px;
                font-weight: 600;
                color: #1f2937;
            }
            QPushButton:hover {
                background-color: #eef2f6;
            }
            QPushButton:disabled {
                color: #9ca3af;
                background-color: #f3f4f6;
                border-color: #e5e7eb;
            }
            #btnPrimario {
                background-color: #2f6f44;
                color: #ffffff;
                border: 1px solid #255a36;
            }
            #btnPrimario:hover {
                background-color: #265c38;
            }
            #btnPrimario:disabled {
                background-color: #9bb8a4;
                border-color: #9bb8a4;
                color: #f3f4f6;
            }
        """)

    def _mostrar_estado(self, titulo: str, detalle: str = "", tipo: str = "info") -> None:
        self.panel_estado.setProperty("estado", tipo)
        self.panel_estado.style().unpolish(self.panel_estado)
        self.panel_estado.style().polish(self.panel_estado)
        self.lbl_estado.setText(titulo)
        self.lbl_detalle.setText(detalle)
        QApplication.processEvents()

    def _habilitar_controles(self, habilitado: bool) -> None:
        self.btn_generar.setEnabled(habilitado)
        self.btn_elegir_excel.setEnabled(habilitado)
        self.txt_cedula.setEnabled(habilitado)
        self.cmb_empresa.setEnabled(habilitado)

    def seleccionar_excel(self) -> None:
        inicio = str(self.ruta_excel.parent) if self.ruta_excel and self.ruta_excel.exists() else str(self.base_dir)
        archivo, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar archivo Excel de Utilidades",
            inicio,
            "Archivos Excel (*.xlsx);;Todos los archivos (*.*)",
        )
        if archivo:
            self.ruta_excel = Path(archivo)
            self.txt_excel.setText(str(self.ruta_excel))
            self.ejecutar_generacion()

    def ejecutar_generacion(self) -> None:
        if self._generando:
            return
        if not self.ruta_excel or not self.ruta_excel.exists():
            self._mostrar_estado(
                "Archivo Excel no encontrado",
                "Por favor selecciona el archivo UTILIDADES_2026.xlsx para continuar.",
                tipo="aviso",
            )
            return

        self._generando = True
        self._habilitar_controles(False)
        self.btn_abrir_carpeta.setEnabled(False)
        self._limpiar_botones_pdf()
        self.pdfs_generados.clear()
        self.lista_recibos.clear()
        self.barra.setValue(0)

        try:
            seleccion = str(self.cmb_empresa.currentData() or "TODAS")
            hojas = list(HOJAS_EMPRESAS) if seleccion == "TODAS" else [seleccion]

            self._mostrar_estado(
                "Leyendo datos del Excel y calculando utilidades...",
                f"Archivo: {self.ruta_excel.name}  |  Empresas: {', '.join(hojas)}",
                tipo="info",
            )

            texto_ced = self.txt_cedula.text().strip()
            cedulas_filtro = [c for c in re.split(r"[\s,;]+", texto_ced) if c] if texto_ced else None

            recibos_por_hoja: list[tuple[str, list[ReciboUtilidades]]] = []
            total_recibos = 0
            for hoja in hojas:
                recs = extraer_recibos(
                    ruta_excel=self.ruta_excel,
                    hoja=hoja,
                    cedulas_filtro=cedulas_filtro,
                )
                if recs:
                    recibos_por_hoja.append((hoja, recs))
                    total_recibos += len(recs)

            if total_recibos == 0:
                self._mostrar_estado(
                    "No se encontraron trabajadores con esa cédula",
                    "Verifica el número ingresado o deja el campo vacío para generar todos los recibos.",
                    tipo="aviso",
                )
                return

            self.barra.setRange(0, total_recibos)
            procesados = 0

            for hoja, recs in recibos_por_hoja:
                anio = recs[0].anio_periodo
                if cedulas_filtro and len(recs) == 1:
                    nombre_pdf = f"Recibo_Utilidades_{anio}_{hoja}_{recs[0].cedula_num}.pdf"
                elif cedulas_filtro:
                    nombre_pdf = f"Recibos_Utilidades_{anio}_{hoja}_Filtrado.pdf"
                else:
                    nombre_pdf = f"Recibos_Utilidades_{anio}_{hoja}.pdf"

                ruta_pdf = self.base_dir / nombre_pdf
                self._mostrar_estado(
                    f"Generando recibos de {recs[0].empresa}...",
                    f"Hoja: {hoja}  |  Tasa: {fmt_bs(recs[0].tasa)} Bs./$",
                    tipo="info",
                )

                def al_progresar(actual: int, _total_hoja: int, rec: ReciboUtilidades) -> None:
                    nonlocal procesados
                    procesados += 1
                    self.barra.setValue(procesados)
                    self.lbl_estado.setText(
                        f"Generando recibo {procesados} de {total_recibos}: [{rec.hoja}] {rec.nombre_formato}"
                    )
                    linea = (
                        f"[{rec.hoja}] #{rec.numero:02d}  {rec.cedula_formato:<14}  "
                        f"{rec.nombre_formato:<32}  {fmt_dias(rec.dias):>4}d  "
                        f"Neto: {fmt_bs(rec.total_a_cobrar_bs):>12} Bs."
                    )
                    item = QListWidgetItem(linea)
                    self.lista_recibos.addItem(item)
                    self.lista_recibos.scrollToItem(item)
                    QApplication.processEvents()

                generar_pdf_recibos(recs, ruta_pdf, progreso_cb=al_progresar, ruta_excel=self.ruta_excel)
                self.pdfs_generados[hoja] = ruta_pdf

            self.barra.setValue(total_recibos)
            self.lista_recibos.scrollToTop()
            resumen_archivos = "  |  ".join(p.name for p in self.pdfs_generados.values())
            self._mostrar_estado(
                f"¡Listo! Se generaron {total_recibos} recibos en {len(self.pdfs_generados)} PDF(s).",
                f"Archivos guardados en {self.base_dir}:  {resumen_archivos}",
                tipo="ok",
            )
            self.btn_abrir_carpeta.setEnabled(True)
            self._actualizar_botones_pdf()

            if self.auto_close_test:
                QTimer.singleShot(400, self.close)

        except PermissionError:
            self._mostrar_estado(
                "No se pudo guardar un PDF porque está abierto en otro programa",
                "Cierra el archivo PDF actual en tu visor/navegador y haz clic en 'Generar Recibos PDF'.",
                tipo="error",
            )
        except Exception as exc:
            self._mostrar_estado(
                "Ocurrió un problema al generar los recibos",
                str(exc),
                tipo="error",
            )
            if not self.auto_close_test:
                QMessageBox.critical(
                    self,
                    "Error al generar recibos",
                    f"Detalle del error:\n{exc}\n\n{traceback.format_exc(limit=3)}",
                )
        finally:
            self._generando = False
            self._habilitar_controles(True)

    def _abrir_ruta(self, ruta: Path) -> None:
        if ruta.exists():
            os.startfile(str(ruta))

    def abrir_carpeta(self) -> None:
        if self.pdfs_generados:
            primero = next(iter(self.pdfs_generados.values()))
            if primero.exists():
                subprocess.Popen(["explorer", "/select,", str(primero)])
                return
        os.startfile(str(self.base_dir))


def main() -> int:
    auto_close = "--auto-close-test" in sys.argv
    app = QApplication(sys.argv[:1])
    app.setApplicationName("Generador de Recibos Grupo Nouma")
    ventana = VentanaRecibos(auto_close_test=auto_close)
    ventana.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
