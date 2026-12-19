"""Consulta e-Kuatia: aplicación de Windows (PyQt6).

Ventana principal con dos procesos, cada uno en su propia ventana:
- Automático: web service SIFEN con el certificado de la empresa (o una
  carpeta de XML ya descargados). Sin intervención.
- Semiautomático (RPA): maneja Edge o Chrome con Selenium en la consulta
  pública de e-Kuatia; la persona resuelve el CAPTCHA de cada factura y la
  app hace el resto.
Ambos piden el CSV con los CDC y generan el mismo Excel.
"""
from __future__ import annotations

import os
import sys
import threading

from PyQt6.QtCore import QObject, Qt, QThread, QUrl, pyqtSignal
from PyQt6.QtGui import QDesktopServices, QFont
from PyQt6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QFileDialog, QFormLayout, QFrame,
    QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMainWindow, QMessageBox,
    QPlainTextEdit, QProgressBar, QPushButton, QRadioButton, QSpinBox,
    QVBoxLayout, QWidget,
)

import facturas_core as core
import updater
from version import __version__

NOMBRE = "Consulta e-Kuatia"
TITULO = f"{NOMBRE}  v{__version__}"

ESTILO = """
QWidget { font-family: 'Segoe UI'; font-size: 10pt; }
QGroupBox { font-weight: 600; border: 1px solid #d0d7de; border-radius: 6px; margin-top: 10px; padding-top: 6px; }
QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; }
QPushButton { padding: 6px 14px; border-radius: 5px; border: 1px solid #c4ccd4; background: #f6f8fa; }
QPushButton:hover { background: #eef2f6; }
QPushButton:disabled { color: #9aa4ae; }
QPushButton#primario { background: #1f4e78; color: white; border: none; font-weight: 600; }
QPushButton#primario:hover { background: #2a6299; }
QPushButton#primario:disabled { background: #9db3c8; }
QPushButton#grande { text-align: left; padding: 14px 18px; font-size: 12pt; font-weight: 600; }
QLabel#titulo { font-size: 16pt; font-weight: 700; }
QLabel#subtitulo { color: #57606a; }
QLabel#estado { font-weight: 600; }
QPlainTextEdit { font-family: Consolas; font-size: 9pt; background: #fbfcfd; }
"""


# =====================================================================
#  Trabajo en segundo plano
# =====================================================================
class Trabajador(QObject):
    log = pyqtSignal(str)
    estado = pyqtSignal(str)
    progreso = pyqtSignal(int, int, str)
    fin = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, ventana: "VentanaProceso", desde: int, hasta: int | None):
        super().__init__()
        self.v = ventana
        self.desde, self.hasta = desde, hasta

    def correr(self):
        al_terminar = None
        try:
            cdcs = core.leer_cdcs(self.v.csv.text())
            self.log.emit(f"CDC encontrados en el CSV: {len(cdcs)}")
            cdcs = cdcs[self.desde - 1:self.hasta]
            if not cdcs:
                raise ValueError("No hay CDC en el rango elegido.")
            self.log.emit(f"Se procesarán: {len(cdcs)} (filas {self.desde} a {self.desde + len(cdcs) - 1})")
            obtener, pausa, al_terminar = self.v.preparar(self, len(cdcs))
            res = core.procesar(
                cdcs, obtener, self.v.salida.text(),
                progreso=lambda i, n, m: self.progreso.emit(i, n, m),
                cancelado=self.v.cancelar.is_set, pausa=pausa,
            )
            self.fin.emit(res)
        except Exception as e:  # noqa: BLE001
            self.error.emit(str(e))
        finally:
            if al_terminar:
                al_terminar()


# =====================================================================
#  Base común de las dos ventanas de proceso
# =====================================================================
class VentanaProceso(QMainWindow):
    titulo = ""
    descripcion = ""
    nombre_excel = "reporte_facturas.xlsx"

    def __init__(self, principal: "Principal"):
        super().__init__()
        self.principal = principal
        self.setWindowTitle(f"{self.titulo} — {NOMBRE}")
        self.resize(820, 740)
        self.cancelar = threading.Event()
        self.hilo: QThread | None = None
        self.trabajador: Trabajador | None = None

        central = QWidget()
        self.setCentralWidget(central)
        lay = QVBoxLayout(central)
        lay.setContentsMargins(16, 14, 16, 14)

        t = QLabel(self.titulo)
        t.setObjectName("titulo")
        d = QLabel(self.descripcion)
        d.setObjectName("subtitulo")
        d.setWordWrap(True)
        lay.addWidget(t)
        lay.addWidget(d)

        # Archivos
        g = QGroupBox("Archivos")
        f = QFormLayout(g)
        self.csv = QLineEdit()
        self.csv.setPlaceholderText("Elige el CSV de ventas con los CDC")
        f.addRow("CSV con CDC:", self._con_boton(self.csv, self._elegir_csv))
        self.salida = QLineEdit(os.path.join(os.path.expanduser("~"), "Documents", self.nombre_excel))
        f.addRow("Guardar Excel en:", self._con_boton(self.salida, self._elegir_salida))
        lay.addWidget(g)

        self.armar_opciones(lay)

        # Rango
        g = QGroupBox("Rango (opcional, para probar con pocas)")
        h = QHBoxLayout(g)
        self.desde = QSpinBox()
        self.desde.setRange(1, 1_000_000)
        self.hasta = QSpinBox()
        self.hasta.setRange(0, 1_000_000)
        self.hasta.setSpecialValueText("hasta el final")
        h.addWidget(QLabel("Desde fila:"))
        h.addWidget(self.desde)
        h.addSpacing(16)
        h.addWidget(QLabel("Hasta fila:"))
        h.addWidget(self.hasta)
        h.addStretch()
        lay.addWidget(g)

        # Botones
        h = QHBoxLayout()
        self.b_iniciar = QPushButton("▶  Iniciar")
        self.b_iniciar.setObjectName("primario")
        self.b_iniciar.clicked.connect(self._iniciar)
        self.b_cancelar = QPushButton("■  Cancelar")
        self.b_cancelar.setEnabled(False)
        self.b_cancelar.clicked.connect(self._cancelar)
        self.b_abrir = QPushButton("Abrir Excel")
        self.b_abrir.setEnabled(False)
        self.b_abrir.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(self.salida.text())))
        h.addWidget(self.b_iniciar)
        h.addWidget(self.b_cancelar)
        h.addStretch()
        h.addWidget(self.b_abrir)
        lay.addLayout(h)

        self.barra = QProgressBar()
        self.barra.setValue(0)
        self.estado = QLabel("Listo.")
        self.estado.setObjectName("estado")
        self.estado.setWordWrap(True)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        lay.addWidget(self.barra)
        lay.addWidget(self.estado)
        lay.addWidget(self.log, 1)

    # ------------------------------------------------------------ ayudas
    @staticmethod
    def _con_boton(campo: QLineEdit, accion) -> QWidget:
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        b = QPushButton("Buscar…")
        b.clicked.connect(accion)
        h.addWidget(campo, 1)
        h.addWidget(b)
        w.boton = b  # type: ignore[attr-defined]
        return w

    def _elegir_csv(self):
        r, _ = QFileDialog.getOpenFileName(self, "Elige el CSV con los CDC", "", "CSV (*.csv);;Todos (*.*)")
        if r:
            self.csv.setText(r)

    def _elegir_salida(self):
        r, _ = QFileDialog.getSaveFileName(self, "Guardar reporte", self.salida.text(), "Excel (*.xlsx)")
        if r:
            self.salida.setText(r if r.lower().endswith(".xlsx") else r + ".xlsx")

    def _log(self, texto):
        self.log.appendPlainText(texto)

    def armar_opciones(self, lay):  # cada ventana agrega lo suyo
        pass

    def validar_opciones(self):  # lanza ValueError si falta algo
        pass

    def preparar(self, trabajador: Trabajador, total: int):
        """En el hilo de trabajo: devuelve (obtener, pausa, al_terminar)."""
        raise NotImplementedError

    def ocupada(self) -> bool:
        return bool(self.hilo and self.hilo.isRunning())

    # ----------------------------------------------------------- proceso
    def _iniciar(self):
        if not os.path.isfile(self.csv.text()):
            self._elegir_csv()  # el RPA necesita el CSV: se lo pedimos al usuario
            if not os.path.isfile(self.csv.text()):
                return
        try:
            if not self.salida.text().lower().endswith(".xlsx"):
                raise ValueError("El reporte debe terminar en .xlsx")
            self.validar_opciones()
            desde = self.desde.value()
            hasta = self.hasta.value() or None
            if hasta is not None and hasta < desde:
                raise ValueError("Rango de filas inválido.")
        except ValueError as e:
            QMessageBox.warning(self, NOMBRE, str(e))
            return

        self.cancelar.clear()
        self.log.clear()
        self.barra.setValue(0)
        self.b_iniciar.setEnabled(False)
        self.b_cancelar.setEnabled(True)
        self.b_abrir.setEnabled(False)

        self.hilo = QThread(self)
        self.trabajador = Trabajador(self, desde, hasta)
        self.trabajador.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajador.correr)
        self.trabajador.log.connect(self._log)
        self.trabajador.estado.connect(self.estado.setText)
        self.trabajador.progreso.connect(self._progreso)
        self.trabajador.fin.connect(self._fin)
        self.trabajador.error.connect(self._error)
        for s in (self.trabajador.fin, self.trabajador.error):
            s.connect(self.hilo.quit)
        self.hilo.start()

    def _cancelar(self):
        self.cancelar.set()
        self.estado.setText("Cancelando…")

    def _progreso(self, i, n, m):
        self.barra.setMaximum(n)
        self.barra.setValue(i)
        self.estado.setText(f"{i} de {n}")
        self._log(m)

    def _fin(self, r):
        resumen = f"Terminado. Con ítems: {r['ok']} · Sin ítems: {r['sin_items']} · Errores: {r['error']}"
        self.estado.setText(resumen)
        self._log(resumen + f"\nExcel: {self.salida.text()}")
        self._terminar(True)
        QMessageBox.information(self, NOMBRE, resumen)

    def _error(self, msg):
        self.estado.setText("Error.")
        self._log("ERROR: " + msg)
        self._terminar(False)
        QMessageBox.critical(self, NOMBRE, msg)

    def _terminar(self, ok):
        self.b_iniciar.setEnabled(True)
        self.b_cancelar.setEnabled(False)
        self.b_abrir.setEnabled(ok and os.path.isfile(self.salida.text()))

    def closeEvent(self, ev):
        if self.ocupada():
            if QMessageBox.question(self, NOMBRE, "Hay una consulta en curso. ¿Cancelarla y cerrar?") \
                    != QMessageBox.StandardButton.Yes:
                ev.ignore()
                return
            self.cancelar.set()
            self.hilo.quit()
            self.hilo.wait(3000)
        ev.accept()


# =====================================================================
#  Proceso automático: SIFEN con certificado / carpeta de XML
# =====================================================================
class VentanaAutomatica(VentanaProceso):
    titulo = "Proceso automático (SIFEN)"
    descripcion = ("Consulta cada CDC en el web service de SIFEN con el certificado digital de la empresa, "
                   "sin CAPTCHA ni intervención. También puede leer una carpeta con XML ya descargados.")
    nombre_excel = "reporte_facturas_sifen.xlsx"

    def armar_opciones(self, lay):
        g = QGroupBox("Origen de los XML")
        v = QVBoxLayout(g)
        self.r_sifen = QRadioButton("Web service SIFEN (certificado de la empresa)")
        self.r_carpeta = QRadioButton("Carpeta con XML ya descargados")
        self.r_sifen.setChecked(True)
        grupo = QButtonGroup(self)
        grupo.addButton(self.r_sifen)
        grupo.addButton(self.r_carpeta)

        self.cert = QLineEdit()
        self.clave = QLineEdit()
        self.clave.setEchoMode(QLineEdit.EchoMode.Password)
        self.ambiente = QComboBox()
        self.ambiente.addItems(list(core.SIFEN_URLS))
        self.carpeta = QLineEdit()

        self.panel_sifen = QWidget()
        f = QFormLayout(self.panel_sifen)
        f.setContentsMargins(22, 0, 0, 0)
        f.addRow("Certificado:", self._con_boton(self.cert, self._elegir_cert))
        fila_clave = QWidget()
        hc = QHBoxLayout(fila_clave)
        hc.setContentsMargins(0, 0, 0, 0)
        b_probar = QPushButton("Probar certificado")
        b_probar.clicked.connect(self._probar_cert)
        hc.addWidget(self.clave, 1)
        hc.addWidget(b_probar)
        f.addRow("Contraseña:", fila_clave)
        self.info_cert = QLabel("Acepta .p12, .pfx, .crt o .pem (con su clave privada).")
        self.info_cert.setObjectName("subtitulo")
        self.info_cert.setWordWrap(True)
        f.addRow("", self.info_cert)
        f.addRow("Ambiente:", self.ambiente)

        self.panel_carpeta = QWidget()
        f = QFormLayout(self.panel_carpeta)
        f.setContentsMargins(22, 0, 0, 0)
        f.addRow("Carpeta de XML:", self._con_boton(self.carpeta, self._elegir_carpeta))

        v.addWidget(self.r_sifen)
        v.addWidget(self.panel_sifen)
        v.addWidget(self.r_carpeta)
        v.addWidget(self.panel_carpeta)
        self.r_sifen.toggled.connect(self._cambiar_fuente)
        self._cambiar_fuente()
        lay.addWidget(g)

    def _cambiar_fuente(self):
        sifen = self.r_sifen.isChecked()
        self.panel_sifen.setEnabled(sifen)
        self.panel_carpeta.setEnabled(not sifen)

    def _elegir_cert(self):
        r, _ = QFileDialog.getOpenFileName(self, "Certificado digital", "",
                                           "Certificado (*.p12 *.pfx *.crt *.cer *.pem *.key);;Todos (*.*)")
        if r:
            self.cert.setText(r)
            self.info_cert.setText("Escribe la contraseña y toca «Probar certificado».")

    def _probar_cert(self):
        """Valida archivo + contraseña en la PC (no se conecta a SIFEN)."""
        if not os.path.isfile(self.cert.text()):
            QMessageBox.warning(self, NOMBRE, "Primero elige el archivo del certificado.")
            return
        try:
            _, cert, _ = core.cargar_credenciales(self.cert.text(), self.clave.text())
            d = core.describir_certificado(cert)
        except Exception as e:  # noqa: BLE001
            self.info_cert.setText("✗ " + str(e))
            self.info_cert.setStyleSheet("color: #b42318")
            QMessageBox.warning(self, NOMBRE, str(e))
            return
        estado = "VENCIDO" if d["vencido"] else "vigente"
        texto = (f"✓ Titular: {d['titular']}" + (f" ({d['serie_titular']})" if d["serie_titular"] else "")
                 + f" · Emisor: {d['emisor']} · Vence: {d['vence']} ({estado})")
        self.info_cert.setText(texto)
        self.info_cert.setStyleSheet("color: #b42318" if d["vencido"] else "color: #1a7f37")

    def _elegir_carpeta(self):
        r = QFileDialog.getExistingDirectory(self, "Carpeta con los XML")
        if r:
            self.carpeta.setText(r)

    def validar_opciones(self):
        if self.r_sifen.isChecked():
            if not os.path.isfile(self.cert.text()):
                raise ValueError("Elige el certificado de la empresa (.p12, .pfx, .crt o .pem).")
        elif not os.path.isdir(self.carpeta.text()):
            raise ValueError("Elige la carpeta con los XML.")

    def preparar(self, trabajador, total):
        if self.r_sifen.isChecked():
            cliente = core.ClienteSifen(self.cert.text(), self.clave.text(),
                                        core.SIFEN_URLS[self.ambiente.currentText()])
            return core.obtener_desde_sifen(cliente), 0.3, cliente.cerrar
        indice = core.indexar_carpeta_xml(self.carpeta.text())
        trabajador.log.emit(f"XML encontrados en la carpeta: {len(indice)}")
        return core.obtener_desde_carpeta(indice), 0.0, None


# =====================================================================
#  Proceso semiautomático (RPA): e-Kuatia en el navegador + CAPTCHA
# =====================================================================
class VentanaSemiautomatica(VentanaProceso):
    titulo = "Proceso semiautomático (e-Kuatia + CAPTCHA)"
    descripcion = ("RPA: abre la consulta pública de e-Kuatia en Edge o Chrome y escribe cada CDC. Tú solo "
                   "resuelves el CAPTCHA (\"No soy un robot\"): la app envía la consulta, lee los ítems y pasa "
                   "a la siguiente factura. No necesita certificado.")
    nombre_excel = "reporte_facturas_ekuatia.xlsx"

    def armar_opciones(self, lay):
        g = QGroupBox("Navegador")
        h = QHBoxLayout(g)
        self.navegador = QComboBox()
        self.navegador.addItems(["Edge", "Chrome"])
        self.espera = QSpinBox()
        self.espera.setRange(15, 3600)
        self.espera.setValue(180)
        self.espera.setSuffix(" s")
        h.addWidget(QLabel("Usar:"))
        h.addWidget(self.navegador)
        h.addSpacing(16)
        h.addWidget(QLabel("Esperar el CAPTCHA hasta:"))
        h.addWidget(self.espera)
        nota = QLabel("Si no se resuelve a tiempo, esa factura queda con error y sigue con la próxima.")
        nota.setObjectName("subtitulo")
        nota.setWordWrap(True)
        h.addWidget(nota, 1)
        lay.addWidget(g)

    def preparar(self, trabajador, total):
        import ekuatia_web

        trabajador.estado.emit("Abriendo el navegador…")
        driver = ekuatia_web.abrir_navegador(self.navegador.currentText())
        consulta = ekuatia_web.ConsultaEkuatia(
            driver, self.espera.value(),
            avisar=trabajador.estado.emit,
            cancelado=self.cancelar.is_set,
        )
        contador = {"n": 0}

        def obtener(cdc):
            contador["n"] += 1
            return consulta.consultar(cdc, contador["n"], total)

        return obtener, 0.0, consulta.cerrar


# =====================================================================
#  Ventana principal
# =====================================================================
class BuscadorUpdate(QObject):
    resultado = pyqtSignal(object, bool)
    descarga = pyqtSignal(int)
    listo = pyqtSignal(str)
    error = pyqtSignal(str)


class Principal(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(TITULO)
        self.setFixedSize(600, 400)
        self.ventanas: dict[type, VentanaProceso] = {}

        central = QWidget()
        self.setCentralWidget(central)
        lay = QVBoxLayout(central)
        lay.setContentsMargins(24, 20, 24, 16)
        t = QLabel(NOMBRE)
        t.setObjectName("titulo")
        s = QLabel("Reporte en Excel de los ítems de las facturas electrónicas a partir del CSV de CDC.")
        s.setObjectName("subtitulo")
        s.setWordWrap(True)
        lay.addWidget(t)
        lay.addWidget(s)
        lay.addSpacing(10)

        for clase, detalle in (
            (VentanaAutomatica, "Web service SIFEN con el certificado de la empresa. Sin intervención."),
            (VentanaSemiautomatica, "RPA en el navegador sobre e-Kuatia. Tú resuelves el CAPTCHA de cada factura."),
        ):
            b = QPushButton(clase.titulo)
            b.setObjectName("grande")
            b.clicked.connect(lambda _=False, c=clase: self.abrir(c))
            d = QLabel(detalle)
            d.setObjectName("subtitulo")
            lay.addWidget(b)
            lay.addWidget(d)
            lay.addSpacing(8)

        lay.addStretch()
        linea = QFrame()
        linea.setFrameShape(QFrame.Shape.HLine)
        linea.setStyleSheet("color: #d0d7de")
        lay.addWidget(linea)
        pie = QHBoxLayout()
        self.l_version = QLabel(f"Versión {__version__}")
        self.l_version.setObjectName("subtitulo")
        b_upd = QPushButton("Buscar actualizaciones")
        b_upd.clicked.connect(lambda: self._buscar_update(False))
        pie.addWidget(self.l_version)
        pie.addStretch()
        pie.addWidget(b_upd)
        lay.addLayout(pie)

        self.upd = BuscadorUpdate()
        self.upd.resultado.connect(self._ofrecer_update)
        self.upd.descarga.connect(lambda p: self.l_version.setText(f"Descargando actualización… {p}%"))
        self.upd.listo.connect(self._instalar)
        self.upd.error.connect(self._error_update)
        if updater.es_ejecutable():
            self._buscar_update(True)

    def abrir(self, clase):
        v = self.ventanas.get(clase)
        if v is None:
            v = self.ventanas[clase] = clase(self)
        v.show()
        v.setWindowState(v.windowState() & ~Qt.WindowState.WindowMinimized)
        v.raise_()
        v.activateWindow()

    def _ocupada(self):
        return any(v.ocupada() for v in self.ventanas.values())

    def closeEvent(self, ev):
        if self._ocupada() and QMessageBox.question(self, NOMBRE, "Hay consultas en curso. ¿Cerrar de todos modos?") \
                != QMessageBox.StandardButton.Yes:
            ev.ignore()
            return
        for v in self.ventanas.values():
            v.cancelar.set()
            v.close()
        ev.accept()
        QApplication.quit()

    # ------------------------------------------------------- actualizaciones
    def _buscar_update(self, silencioso):
        def tarea():
            try:
                self.upd.resultado.emit(updater.buscar_actualizacion(), silencioso)
            except Exception as e:  # noqa: BLE001 - sin internet, etc.
                if not silencioso:
                    self.upd.error.emit(str(e))
        threading.Thread(target=tarea, daemon=True).start()

    def _ofrecer_update(self, info, silencioso):
        if info is None:
            if not silencioso:
                QMessageBox.information(self, NOMBRE, f"Ya tienes la última versión (v{__version__}).")
            return
        if not info["url"] or not updater.es_ejecutable():
            QMessageBox.information(self, NOMBRE, f"Hay una versión nueva v{info['version']}.\n"
                                                  f"Descárgala en:\n{info['pagina']}")
            return
        notas = info["notas"][:800] or "(sin notas)"
        r = QMessageBox.question(self, NOMBRE, f"Hay una versión nueva: v{info['version']} (tienes v{__version__}).\n\n"
                                               f"Novedades:\n{notas}\n\n¿Descargar e instalar ahora? La app se reiniciará.")
        if r != QMessageBox.StandardButton.Yes:
            return
        if self._ocupada():
            QMessageBox.warning(self, NOMBRE, "Espera a que termine (o cancela) la consulta en curso.")
            return

        def tarea():
            try:
                def prog(h, t):
                    if t:
                        self.upd.descarga.emit(h * 100 // t)
                self.upd.listo.emit(updater.descargar(info["url"], prog))
            except Exception as e:  # noqa: BLE001
                self.upd.error.emit(str(e))
        threading.Thread(target=tarea, daemon=True).start()

    def _instalar(self, ruta):
        updater.instalar_y_reiniciar(ruta)
        QApplication.quit()

    def _error_update(self, msg):
        self.l_version.setText(f"Versión {__version__}")
        QMessageBox.critical(self, NOMBRE, "No se pudo buscar/descargar la actualización:\n" + msg)


def main():
    app = QApplication(sys.argv)
    app.setApplicationName(NOMBRE)
    app.setStyle("Fusion")
    app.setStyleSheet(ESTILO)
    app.setFont(QFont("Segoe UI", 10))
    w = Principal()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
