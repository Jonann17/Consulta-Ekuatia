"""RPA NY STORE: aplicación de Windows (PyQt6).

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

from PyQt6.QtCore import QDate, QObject, Qt, QThread, QUrl, pyqtSignal
from PyQt6.QtGui import QDesktopServices
from PyQt6.QtWidgets import (
    QApplication, QButtonGroup, QCheckBox, QComboBox, QDateEdit, QDialog, QFileDialog, QFormLayout,
    QGroupBox, QHBoxLayout, QHeaderView, QInputDialog, QLabel, QLineEdit, QMainWindow, QMessageBox,
    QPlainTextEdit, QProgressBar, QPushButton, QRadioButton, QSpinBox, QTableWidget,
    QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
)

import facturas_core as core
import tienda
import sisplan_produto
import sisplan_web
import updater
import tema
from version import __version__

NOMBRE = "RPA NY STORE"
NAVEGADORES = ["Chrome", "Edge"] if sys.platform == "darwin" else ["Edge", "Chrome"]
TITULO = f"{NOMBRE}  v{__version__}"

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
        try:
            self.v.trabajar(self)
        except Exception as e:  # noqa: BLE001
            self.error.emit(str(e))


class _SenalesEmergente(QObject):
    pregunta = pyqtSignal(str, object)
    retirar = pyqtSignal()


class Emergentes:
    """Preguntas del robot en una ventana emergente, siempre encima del navegador. Se piden desde el hilo de trabajo."""

    def armar_emergentes(self):
        self._respondido = threading.Event()
        self._respuesta = 0
        self._emergente: QMessageBox | None = None
        self.emergentes = _SenalesEmergente()
        self.emergentes.pregunta.connect(self._preguntar)
        self.emergentes.retirar.connect(self._retirar_emergente)

    def _pedir(self, texto, opciones, cerrado=lambda: False) -> int:
        """Devuelve el número de la opción tocada. Se detiene si la persona cancela o cierra el navegador."""
        self._respondido.clear()
        self.emergentes.pregunta.emit(texto, opciones)
        while not self._respondido.wait(0.4):
            motivo = "Detenido por ti." if self.cancelar.is_set() else "Se cerró el navegador." if cerrado() else ""
            if motivo:
                self.emergentes.retirar.emit()
                raise core.DetenerProceso(motivo)
        return self._respuesta

    def _confirmar_sesion(self, robot, nueva: bool, avisar, accion: str):
        """Espera a que la persona inicie sesión y confirme. Si ya estaba adentro, seguir alcanza como confirmación."""
        texto = f"Inicia sesión en Sisplan.\n\nCuando hayas entrado, confirma y el robot {accion}."
        previo = ""
        while nueva or not robot.sesion_iniciada():
            avisar("Esperando tu confirmación en la ventana emergente.")
            if self._pedir(previo + texto, ["Confirmar automatización", "Detener"], robot.cerrado) != 0:
                raise core.DetenerProceso("Detenido por ti.")
            nueva, previo = False, "Sisplan todavía está en la pantalla de inicio de sesión.\n\n"

    def _preguntar(self, texto, opciones):
        # sin ventana madre: así sigue a la vista aunque la app esté minimizada
        self._emergente = m = QMessageBox()
        m.setWindowTitle(NOMBRE)
        m.setIcon(QMessageBox.Icon.Question)
        m.setText(texto)
        m.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint)
        botones = [m.addButton(o, QMessageBox.ButtonRole.ActionRole) for o in opciones]
        botones[0].setObjectName("primario")
        botones[0].style().unpolish(botones[0])  # para que tome el estilo del botón principal
        botones[0].style().polish(botones[0])
        m.setEscapeButton(botones[-1])
        m.show()
        # abajo a la derecha, para no tapar el inicio de sesión
        zona = self.screen().availableGeometry()
        m.move(zona.right() - m.frameGeometry().width() - 24, zona.bottom() - m.frameGeometry().height() - 24)
        QApplication.beep()
        m.exec()
        self._respuesta = botones.index(m.clickedButton()) if m.clickedButton() in botones else len(opciones) - 1
        self._emergente = None
        self._respondido.set()

    def _retirar_emergente(self):
        if self._emergente is not None:
            self._emergente.reject()


# =====================================================================
#  Base común de las dos ventanas de proceso
# =====================================================================
class VentanaProceso(Emergentes, QMainWindow):
    titulo = ""
    descripcion = ""
    nombre_excel = "reporte_facturas.xlsx"
    rotulo_archivo = "CSV con CDC:"
    ayuda_archivo = "Elige el CSV de ventas con los CDC"
    filtro_archivo = "CSV (*.csv);;Todos (*.*)"
    unidad = "fila"

    def __init__(self, principal: "Principal"):
        super().__init__()
        self.principal = principal
        self.setWindowTitle(f"{self.titulo} — {NOMBRE}")
        tema.tamano(self, 820, 740)
        self.cancelar = threading.Event()
        self.hilo: QThread | None = None
        self.trabajador: Trabajador | None = None
        self.armar_emergentes()

        central = QWidget()
        self.setCentralWidget(central)
        lay = tema.armar(central, self.titulo, self.descripcion)

        # Archivos
        g = QGroupBox("Archivos")
        f = QFormLayout(g)
        self.csv = QLineEdit()
        self.csv.setPlaceholderText(self.ayuda_archivo)
        f.addRow(self.rotulo_archivo, self._con_boton(self.csv, self._elegir_csv))
        self.salida = QLineEdit(os.path.join(os.path.expanduser("~"), "Documents", self.nombre_excel))
        f.addRow("Guardar Excel en:", self._con_boton(self.salida, self._elegir_salida))
        lay.addWidget(g)

        self.armar_opciones(lay)

        # Rango
        g = QGroupBox("Rango (opcional, para hacer una prueba)")
        h = QHBoxLayout(g)
        self.desde = QSpinBox()
        self.desde.setRange(1, 1_000_000)
        self.hasta = QSpinBox()
        self.hasta.setRange(0, 1_000_000)
        self.hasta.setSpecialValueText("hasta el final")
        h.addWidget(QLabel(f"Desde {self.unidad}:"))
        h.addWidget(self.desde)
        h.addSpacing(16)
        h.addWidget(QLabel(f"Hasta {self.unidad}:"))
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
        r, _ = QFileDialog.getOpenFileName(self, self.ayuda_archivo, "", self.filtro_archivo)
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

    def trabajar(self, t: Trabajador):
        """En el hilo de trabajo: hace todo el proceso y emite t.fin."""
        al_terminar = None
        try:
            cdcs = core.leer_cdcs(self.csv.text())
            t.log.emit(f"CDC encontrados en el CSV: {len(cdcs)}")
            cdcs = cdcs[t.desde - 1:t.hasta]
            if not cdcs:
                raise ValueError("No hay CDC en el rango elegido.")
            t.log.emit(f"Se procesarán: {len(cdcs)} (filas {t.desde} a {t.desde + len(cdcs) - 1})")
            obtener, pausa, al_terminar = self.preparar(t, len(cdcs))
            t.fin.emit(core.procesar(cdcs, obtener, self.salida.text(), progreso=t.progreso.emit,
                                     cancelado=self.cancelar.is_set, pausa=pausa))
        finally:
            if al_terminar:
                al_terminar()

    def resumen(self, r) -> str:
        return f"Terminado. Con ítems: {r['ok']} · Sin ítems: {r['sin_items']} · Errores: {r['error']}"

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
        resumen = self.resumen(r)
        self.estado.setText(resumen.split("\n")[0])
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
            self.info_cert.setStyleSheet("color: #d7192b")
            QMessageBox.warning(self, NOMBRE, str(e))
            return
        estado = "VENCIDO" if d["vencido"] else "vigente"
        texto = (f"✓ Titular: {d['titular']}" + (f" ({d['serie_titular']})" if d["serie_titular"] else "")
                 + f" · Emisor: {d['emisor']} · Vence: {d['vence']} ({estado})")
        self.info_cert.setText(texto)
        self.info_cert.setStyleSheet("color: #d7192b" if d["vencido"] else "color: #1e7d3a")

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
        self.navegador.addItems(NAVEGADORES)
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
        try:
            driver.get(ekuatia_web.URL_CONSULTA)
            trabajador.estado.emit("Esperando tu confirmación en la ventana emergente.")
            if self._pedir("Se abrió e-Kuatia. Cuando la página esté lista, confirma y el robot empieza a escribir los CDC.\n\n"
                           "Tú solo resuelves el CAPTCHA de cada factura.", ["Confirmar automatización", "Detener"],
                           lambda: ekuatia_web.cerrado(driver)) != 0:
                raise core.DetenerProceso("Detenido por ti.")
        except Exception as e:
            cerrada = ekuatia_web.cerrado(driver)
            consulta.cerrar()
            if cerrada and not isinstance(e, core.DetenerProceso):
                raise core.DetenerProceso("Se cerró el navegador.") from e
            raise
        contador = {"n": 0}

        def obtener(cdc):
            contador["n"] += 1
            return consulta.consultar(cdc, contador["n"], total)

        return obtener, 0.0, consulta.cerrar


# =====================================================================
#  Comprobador de tienda
# =====================================================================
class _Senales(QObject):
    # cada señal lleva (nº de corrida, datos): si la ventana se cerró o empezó otra corrida, se descarta
    clasificado = pyqtSignal(object)
    listo = pyqtSignal(object)
    error = pyqtSignal(object)


class ComboSinRueda(QComboBox):
    """Combo que no cambia con la rueda del mouse (así, al bajar por una tabla larga, no se cambian
    tiendas sin querer: la rueda mueve la tabla)."""

    def wheelEvent(self, ev):  # noqa: N802
        ev.ignore()


SIN_ELEGIR = "⚠ elige la tienda"


class DialogoRevision(QDialog):
    """Facturas en las que el robot no estaba seguro: la persona elige la tienda."""

    SIN_DECIDIR = "(sin decidir)"

    def __init__(self, padre, resultados, tiendas, previas: dict | None = None):
        super().__init__(padre)
        self.setWindowTitle(f"Revisar facturas dudosas — {NOMBRE}")
        self.resize(1100, 620)
        self.resultados = resultados
        v = QVBoxLayout(self)
        t = QLabel(f"El robot no estaba seguro de {len(resultados)} factura(s). Elige la tienda de cada una "
                   "(pasa el mouse sobre «Productos» para ver todos). Las que dejes «sin decidir» quedan en la hoja "
                   "«Revisar a mano» del Excel.")
        t.setWordWrap(True)
        v.addWidget(t)
        self.tabla = QTableWidget(len(resultados), 7)
        self.tabla.setHorizontalHeaderLabels(["Nro. Factura", "Fecha", "Total", "Productos", "Sugerencia del robot",
                                              "Seguridad", "Tienda"])
        hh = self.tabla.horizontalHeader()
        for i in range(7):
            hh.setSectionResizeMode(i, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        opciones = [self.SIN_DECIDIR] + list(tiendas)
        for fila, r in enumerate(resultados):
            f = r.factura
            prods = [f"{it.get('cantidad')} × {it.get('descripcion') or it.get('codigo')}" for it in f.items]
            celdas = [f.numero, str(f.fecha)[:16].replace("T", " "),
                      f"{f.total:,.0f}".replace(",", ".") if isinstance(f.total, (int, float)) else str(f.total or ""),
                      "; ".join(prods), r.sugerida or "—",
                      f"{r.seguridad:.0%}" if r.seguridad is not None else "—"]
            for col, texto in enumerate(celdas):
                item = QTableWidgetItem(texto)
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                if col == 3:
                    item.setToolTip("\n".join(prods) + f"\n\n{r.motivo}")
                self.tabla.setItem(fila, col, item)
            combo = ComboSinRueda()
            combo.addItems(opciones)
            antes = (previas or {}).get(f.cdc)
            if antes in tiendas:
                combo.setCurrentText(antes)  # lo que ya habías decidido para esta factura
            self.tabla.setCellWidget(fila, 6, combo)
        v.addWidget(self.tabla, 1)
        h = QHBoxLayout()
        b = QPushButton("Usar la sugerencia del robot en todas")
        b.clicked.connect(self._usar_sugerencias)
        h.addWidget(b)
        b = QPushButton("Dejar todas sin decidir")
        b.clicked.connect(lambda: [self.tabla.cellWidget(i, 6).setCurrentIndex(0) for i in range(self.tabla.rowCount())])
        h.addWidget(b)
        h.addStretch()
        b = QPushButton("Cancelar")
        b.clicked.connect(self.reject)
        h.addWidget(b)
        b = QPushButton("Guardar decisiones y generar Excel")
        b.setObjectName("primario")
        b.clicked.connect(self.accept)
        h.addWidget(b)
        v.addLayout(h)

    def _usar_sugerencias(self):
        for i, r in enumerate(self.resultados):
            if r.sugerida:
                self.tabla.cellWidget(i, 6).setCurrentText(r.sugerida)

    def decisiones(self) -> dict[str, str]:
        out = {}
        for i, r in enumerate(self.resultados):
            t = self.tabla.cellWidget(i, 6).currentText()
            if t != self.SIN_DECIDIR:
                out[r.factura.cdc] = t
        return out


class VentanaTiendas(QMainWindow):
    titulo = "Comprobador de tienda"
    descripcion = ("Aprende qué se vende en cada tienda con las facturas de este mes y separa por tienda las "
                   "facturas de otro período (p. ej. las recuperadas con el proceso automático). Las facturas de las "
                   "que no está seguro te las muestra al final para que decidas tú.")

    def __init__(self, principal):
        super().__init__()
        self.principal = principal
        self.setWindowTitle(f"{self.titulo} — {NOMBRE}")
        tema.tamano(self, 940, 860)
        self.cancelar = threading.Event()  # la ventana principal lo marca al cerrar todo
        self.hilo: threading.Thread | None = None
        self.facturas: list = []
        self.con_error = 0  # facturas del reporte que no se pudieron consultar
        self.campos: list[str] = list(tienda.CAMPOS_BASE)
        self.cfg = tienda.cargar_config()
        self.modelo = tienda.Modelo.cargar()
        self.corrida = 0
        self.decisiones_previas: dict[str, str] = {}
        self.senales = _Senales()
        self.senales.clasificado.connect(self._revisar)
        self.senales.listo.connect(self._listo)
        self.senales.error.connect(self._error)

        central = QWidget()
        self.setCentralWidget(central)
        lay = tema.armar(central, self.titulo, self.descripcion)

        g = QGroupBox("Tiendas")
        f = QFormLayout(g)
        self.tiendas = QLineEdit(", ".join(self.cfg.tiendas))
        self.tiendas.setToolTip("Nombres de las tiendas separados por coma. La primera es la Tienda 1.")
        self._tiendas_antes = self._lista_tiendas()
        self.tiendas.editingFinished.connect(self._refrescar_tiendas)
        f.addRow("Tienda 1, Tienda 2:", self.tiendas)
        lay.addWidget(g)

        self.tabs = QTabWidget()
        self.tabs.addTab(self._tab_entrenar(), "1. Aprender con este mes")
        self.tabs.addTab(self._tab_reglas(), "Reglas (opcional)")
        self.tabs.addTab(self._tab_productos(), "Bases de productos")
        lay.addWidget(self.tabs, 1)

        g = QGroupBox("2. Separar por tienda")
        f = QFormLayout(g)
        self.entrada = QLineEdit()
        self.entrada.setPlaceholderText("Excel del proceso automático del período a separar (p. ej. lo recuperado)")
        self.entrada.editingFinished.connect(self._cargar_reporte)
        f.addRow("Excel a separar:", VentanaProceso._con_boton(self.entrada, self._elegir_entrada))
        self.salida = QLineEdit(os.path.join(os.path.expanduser("~"), "Documents", "salida_por_tienda.xlsx"))
        f.addRow("Guardar resultado en:", VentanaProceso._con_boton(self.salida, self._elegir_salida))
        fila = QWidget()
        hf = QHBoxLayout(fila)
        hf.setContentsMargins(0, 0, 0, 0)
        self.umbral = QSpinBox()
        self.umbral.setRange(50, 100)
        self.umbral.setSuffix(" %")
        self.umbral.setValue(self.cfg.umbral)
        hf.addWidget(self.umbral)
        hf.addWidget(QLabel("(si el robot está menos seguro que esto, te pregunta a ti)"))
        hf.addStretch()
        f.addRow("Seguridad mínima:", fila)
        self.c_aprender = QCheckBox("Aprender también de mis decisiones manuales")
        self.c_aprender.setChecked(self.cfg.aprender_decisiones)
        f.addRow("", self.c_aprender)
        self.info = QLabel("")
        self.info.setObjectName("subtitulo")
        self.info.setWordWrap(True)
        f.addRow("", self.info)
        lay.addWidget(g)

        h = QHBoxLayout()
        self.b_comprobar = QPushButton("▶  Separar por tienda")
        self.b_comprobar.setObjectName("primario")
        self.b_comprobar.clicked.connect(self._comprobar)
        self.b_abrir = QPushButton("Abrir Excel")
        self.b_abrir.setEnabled(False)
        self.b_abrir.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(self.salida.text())))
        self.b_carpeta = QPushButton("Abrir carpeta")
        self.b_carpeta.setEnabled(False)
        self.b_carpeta.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(
            os.path.dirname(os.path.abspath(self.salida.text())))))
        h.addWidget(self.b_comprobar)
        h.addStretch()
        h.addWidget(self.b_carpeta)
        h.addWidget(self.b_abrir)
        lay.addLayout(h)
        self.estado = QLabel("Listo.")
        self.estado.setObjectName("estado")
        self.estado.setWordWrap(True)
        lay.addWidget(self.estado)

        for t_, rutas in self.cfg.entrenamiento.items():
            for ruta in rutas:
                self._fila_entrenamiento(t_, ruta)
        self._poner_reglas(self.cfg.reglas)
        self._poner_productos()
        self._mostrar_modelo()

    # ------------------------------------------------------------ pestaña: aprender
    def _tab_entrenar(self):
        w = QWidget()
        v = QVBoxLayout(w)
        ayuda = QLabel("Agrega los Excel de ESTE MES de cada tienda (generados con el proceso automático a partir del "
                       "CSV de cada tienda) o un reporte de ventas por tienda con la columna de código de producto. "
                       "El robot aprende qué productos y qué tipo de artículos vende cada tienda.")
        ayuda.setWordWrap(True)
        ayuda.setObjectName("subtitulo")
        v.addWidget(ayuda)
        self.t_entrena = QTableWidget(0, 2)
        self.t_entrena.setHorizontalHeaderLabels(["Tienda", "Archivo de este mes"])
        self.t_entrena.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.t_entrena.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        v.addWidget(self.t_entrena, 1)
        h = QHBoxLayout()
        b = QPushButton("Agregar archivo…")
        b.clicked.connect(self._agregar_entrenamiento)
        h.addWidget(b)
        b = QPushButton("Quitar")
        b.clicked.connect(lambda: self._quitar_fila(self.t_entrena))
        h.addWidget(b)
        h.addStretch()
        b = QPushButton("Aprender")
        b.setObjectName("primario")
        b.clicked.connect(self._entrenar)
        h.addWidget(b)
        v.addLayout(h)
        self.l_modelo = QLabel("")
        self.l_modelo.setWordWrap(True)
        self.l_modelo.setMinimumHeight(44)
        self.l_modelo.setAlignment(Qt.AlignmentFlag.AlignTop)
        v.addWidget(self.l_modelo)
        return w

    def _fila_entrenamiento(self, t="", ruta=""):
        r = self.t_entrena.rowCount()
        self.t_entrena.insertRow(r)
        self.t_entrena.setCellWidget(r, 0, self._combo(self._lista_tiendas(), t))
        item = QTableWidgetItem(ruta)
        item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
        item.setToolTip(ruta)
        self.t_entrena.setItem(r, 1, item)

    def _agregar_entrenamiento(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "Facturas de este mes de una tienda", "",
                                                "Excel o CSV (*.xlsx *.xlsm *.csv *.txt)")
        if not rutas:
            return
        ts = self._lista_tiendas()
        # sugiere la tienda por el nombre del archivo
        nombre = os.path.basename(rutas[0]).upper()
        sugerida = next((t for t in reversed(ts) if any(p in nombre for p in _norm_palabras(t))), ts[0])
        for ruta in rutas:
            self._fila_entrenamiento(sugerida, ruta)

    def _archivos_entrenamiento(self) -> dict[str, list[str]]:
        out: dict[str, list[str]] = {}
        for r in range(self.t_entrena.rowCount()):
            out.setdefault(self.t_entrena.cellWidget(r, 0).currentText(), []).append(self.t_entrena.item(r, 1).text())
        return out

    def _entrenar(self):
        self._refrescar_tiendas()
        falta = self._sin_elegir()
        if falta and any(self.t_entrena.cellWidget(r, 0).currentText() == SIN_ELEGIR
                         for r in range(self.t_entrena.rowCount())):
            QMessageBox.warning(self, NOMBRE, falta)
            return
        archivos = self._archivos_entrenamiento()
        if not archivos:
            QMessageBox.warning(self, NOMBRE, "Agrega al menos un archivo de este mes de cada tienda.")
            return
        info_cols = []
        try:
            for rutas in archivos.values():
                for ruta in rutas:
                    info: dict = {}
                    tienda.leer_entrenamiento(ruta, info)
                    if info.get("tipo") == "tabla":
                        info_cols.append(f"• {os.path.basename(ruta)}: código = «{info['codigo'] or '—'}», "
                                         f"descripción = «{info['descripcion'] or '—'}»")
            modelo = tienda.entrenar(archivos, self._lista_tiendas())
            ev = tienda.autoevaluar(archivos, self._lista_tiendas(), self.umbral.value() / 100)
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, NOMBRE, str(e))
            return
        self.modelo = modelo
        try:
            modelo.guardar()
            tienda.guardar_config(self._config_actual())
        except OSError:
            pass
        prueba = ""
        if ev.get("probadas"):
            prueba = (f"\n\nPrueba: separé {ev['probadas']} facturas que no usé para aprender (una de cada 5 de "
                      f"cada tienda) y acerté {ev['aciertos']} ({ev['aciertos'] / ev['probadas']:.0%}).")
            flojas = []
            for t, d in ev.get("por_tienda", {}).items():
                if not d["probadas"]:
                    prueba += f"\n• {t}: muy pocas facturas para probar."
                    continue
                pct = d["aciertos"] / d["probadas"]
                perdidas = d["seguras"] - d["aciertos_seguros"]
                prueba += f"\n• {t}: acerté {d['aciertos']} de {d['probadas']} ({pct:.0%})."
                if perdidas:
                    prueba += f" {perdidas} de las suyas las asigné a otra tienda sin preguntarte."
                    if perdidas / d["probadas"] > 0.05:
                        flojas.append(t)
                if d.get("asignadas"):
                    mal = d["asignadas_mal"] / d["asignadas"]
                    prueba += (f" Asigné solo (sin preguntarte) {d['asignadas']} a {t}: "
                               f"{d['asignadas_mal']} eran de otra tienda ({mal:.0%}).")
                    if mal > 0.1 and t not in flojas:
                        flojas.append(t)
                elif pct < 0.8 and t not in flojas:
                    flojas.append(t)
            if flojas:
                prueba += ("\n\n⚠ Todavía se equivoca con " + ", ".join(flojas) + ". Agrega más facturas de este "
                           "mes de cada tienda, o sube la «Seguridad mínima» para que te pregunte más.")
        if info_cols:
            prueba += "\n\nColumnas que usé:\n" + "\n".join(info_cols)
        self._mostrar_modelo()
        QMessageBox.information(self, NOMBRE, "Aprendizaje listo.\n\n" + self.l_modelo.text() + prueba)

    def _mostrar_modelo(self):
        if not self.modelo:
            self.l_modelo.setText("Todavía no aprendió. Agrega los archivos de este mes y toca «Aprender».")
            return
        r = self.modelo.resumen()
        partes = [f"{t}: {r['facturas'].get(t, 0)} facturas, {r['exclusivos'].get(t, 0)} productos propios"
                  for t in self.modelo.tiendas]
        self.l_modelo.setText("✓ Aprendido · " + " · ".join(partes) +
                              f" · {r['compartidos']} productos en ambas · {r['productos']} productos en total")

    # ------------------------------------------------------------ pestaña: reglas
    def _tab_reglas(self):
        w = QWidget()
        v = QVBoxLayout(w)
        ayuda = QLabel("Opcional. Las reglas mandan sobre lo aprendido: si una se cumple, la factura va a esa tienda "
                       "sin preguntar (p. ej. «Establecimiento es igual a 002 → New York Performance»). Se revisan de "
                       "arriba hacia abajo. «entre horas» se escribe 08:00-14:00.")
        ayuda.setWordWrap(True)
        ayuda.setObjectName("subtitulo")
        v.addWidget(ayuda)
        self.t_reglas = QTableWidget(0, 4)
        self.t_reglas.setHorizontalHeaderLabels(["Campo", "Condición", "Valor", "Tienda"])
        hh = self.t_reglas.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        hh.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        v.addWidget(self.t_reglas, 1)
        h = QHBoxLayout()
        for texto, accion in (("Agregar regla", lambda: self._fila_regla()),
                              ("Quitar", lambda: self._quitar_fila(self.t_reglas)),
                              ("▲ Subir", lambda: self._mover_regla(-1)),
                              ("▼ Bajar", lambda: self._mover_regla(1)),
                              ("Ver valores del campo", self._ver_valores)):
            b = QPushButton(texto)
            b.clicked.connect(accion)
            h.addWidget(b)
        h.addStretch()
        v.addLayout(h)
        return w

    def _tab_productos(self):
        w = QWidget()
        v = QVBoxLayout(w)
        ayuda = QLabel("Agrega la base de productos de cada tienda. Si una sola tienda tiene todos los productos de la "
                       "factura, va a esa tienda. Si no se puede saber (los tienen las dos, o falta alguno), decide lo "
                       "aprendido o te pregunta a ti.")
        ayuda.setWordWrap(True)
        ayuda.setObjectName("subtitulo")
        v.addWidget(ayuda)
        self.c_usar_prod = QCheckBox("Usar las bases de productos")
        v.addWidget(self.c_usar_prod)
        self.t_bases = QTableWidget(0, 2)
        self.t_bases.setHorizontalHeaderLabels(["Tienda", "Base de productos de esa tienda"])
        self.t_bases.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.t_bases.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.t_bases.setMinimumHeight(90)
        v.addWidget(self.t_bases, 1)
        h = QHBoxLayout()
        b = QPushButton("Agregar base de una tienda…")
        b.clicked.connect(self._agregar_base)
        h.addWidget(b)
        b = QPushButton("Quitar")
        b.clicked.connect(lambda: self._quitar_fila(self.t_bases))
        h.addWidget(b)
        h.addStretch()
        v.addLayout(h)
        v.addWidget(QLabel("O, si es un solo archivo para las dos tiendas, con una columna que dice la tienda:"))
        f = QFormLayout()
        self.prod_ruta = QLineEdit()
        f.addRow("Archivo (.xlsx/.csv):", VentanaProceso._con_boton(self.prod_ruta, self._elegir_productos))
        self.prod_hoja = QComboBox()
        self.prod_hoja.setToolTip("Hoja del Excel donde está la lista de productos con su tienda.")
        self.prod_hoja.currentTextChanged.connect(lambda _: self._cargar_columnas_prod(
            self.prod_codigo.currentText(), self.prod_tienda.currentText(), cambiar_hoja=False))
        f.addRow("Hoja:", self.prod_hoja)
        self.prod_codigo = QComboBox()
        self.prod_tienda = QComboBox()
        self.prod_tienda.currentTextChanged.connect(lambda _: self._cargar_valores_prod())
        f.addRow("Columna del código:", self.prod_codigo)
        f.addRow("Columna de la tienda:", self.prod_tienda)
        v.addLayout(f)
        v.addWidget(QLabel("¿A qué tienda corresponde cada valor de esa columna?"))
        self.t_mapa = QTableWidget(0, 2)
        self.t_mapa.setHorizontalHeaderLabels(["Valor en la base", "Tienda"])
        self.t_mapa.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        v.addWidget(self.t_mapa, 1)
        return w

    def _fila_base(self, t="", ruta=""):
        r = self.t_bases.rowCount()
        self.t_bases.insertRow(r)
        self.t_bases.setCellWidget(r, 0, self._combo(self._lista_tiendas(), t))
        item = QTableWidgetItem(ruta)
        item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
        item.setToolTip(ruta)
        self.t_bases.setItem(r, 1, item)

    def _agregar_base(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "Base de productos de una tienda", "",
                                                "Excel o CSV (*.xlsx *.xlsm *.csv *.txt)")
        for ruta in rutas:
            info: dict = {}
            try:
                tienda.leer_base_tienda(ruta, info)
            except Exception as e:  # noqa: BLE001
                QMessageBox.warning(self, NOMBRE, f"No se pudo leer la base {os.path.basename(ruta)}:\n{e}")
                continue
            ts = self._lista_tiendas()
            nombre = tienda._norm(os.path.basename(ruta))
            t = next((t for t in reversed(ts) if any(p in nombre for p in _norm_palabras(t))), "")
            if not t:
                usadas = self._bases_de_tabla()
                t = next((t for t in ts if t not in usadas), ts[0])
            t, ok = QInputDialog.getItem(self, NOMBRE, f"{os.path.basename(ruta)}\n{info['productos']} productos "
                                         f"(código en la columna «{info['columna']}»).\n\n¿De qué tienda es?",
                                         ts, ts.index(t), False)
            if ok:
                self._fila_base(t, ruta)
                self.c_usar_prod.setChecked(True)

    def _bases_de_tabla(self) -> dict[str, list[str]]:
        out: dict[str, list[str]] = {}
        for r in range(self.t_bases.rowCount()):
            out.setdefault(self.t_bases.cellWidget(r, 0).currentText(), []).append(self.t_bases.item(r, 1).text())
        return out

    # ------------------------------------------------------------ ayudas de tabla
    def _lista_tiendas(self) -> list[str]:
        ts = [t.strip() for t in self.tiendas.text().split(",") if t.strip()]
        return list(dict.fromkeys(ts)) or ["NY Store", "New York Performance"]

    def _combo(self, opciones, actual="", editable=False):
        c = ComboSinRueda()
        c.setEditable(editable)
        c.addItems(opciones)
        if actual:
            i = c.findText(actual)
            if i >= 0:
                c.setCurrentIndex(i)
            elif editable:
                c.setEditText(actual)
            else:
                # no existe más: no se cambia en silencio a otra tienda, se pide elegir
                c.insertItem(0, SIN_ELEGIR)
                c.setCurrentIndex(0)
        return c

    def _sin_elegir(self) -> str | None:
        """Describe la primera tienda sin elegir en las tablas, o None."""
        for tabla, col, donde in ((self.t_entrena, 0, "Aprender con este mes"), (self.t_reglas, 3, "Reglas"),
                                  (self.t_bases, 0, "Bases de productos"), (self.t_mapa, 1, "Bases de productos")):
            for r in range(tabla.rowCount()):
                w = tabla.cellWidget(r, col)
                if w is not None and w.currentText() == SIN_ELEGIR:
                    return f"En «{donde}», fila {r + 1}, la tienda ya no existe: elige a qué tienda corresponde."
        return None

    def _fila_regla(self, regla=None):
        r = self.t_reglas.rowCount()
        self.t_reglas.insertRow(r)
        regla = regla or tienda.Regla(self.campos[0] if self.campos else "", "es igual a", "", self._lista_tiendas()[0])
        campos = list(dict.fromkeys(self.campos + ([regla.campo] if regla.campo else [])))
        self.t_reglas.setCellWidget(r, 0, self._combo(campos, regla.campo, editable=True))
        self.t_reglas.setCellWidget(r, 1, self._combo(tienda.OPERADORES, regla.operador))
        self.t_reglas.setItem(r, 2, QTableWidgetItem(regla.valor))
        self.t_reglas.setCellWidget(r, 3, self._combo(self._lista_tiendas(), regla.tienda))

    def _quitar_fila(self, tabla):
        r = tabla.currentRow()
        if r >= 0:
            tabla.removeRow(r)

    def _reglas_de_tabla(self) -> list:
        reglas = []
        for r in range(self.t_reglas.rowCount()):
            valor = self.t_reglas.item(r, 2)
            reglas.append(tienda.Regla(
                self.t_reglas.cellWidget(r, 0).currentText().strip(),
                self.t_reglas.cellWidget(r, 1).currentText(),
                (valor.text() if valor else "").strip(),
                self.t_reglas.cellWidget(r, 3).currentText(),
            ))
        return reglas

    def _poner_reglas(self, reglas):
        self.t_reglas.setRowCount(0)
        for r in reglas:
            self._fila_regla(r)

    def _mover_regla(self, paso):
        r = self.t_reglas.currentRow()
        reglas = self._reglas_de_tabla()
        n = r + paso
        if r < 0 or not 0 <= n < len(reglas):
            return
        reglas[r], reglas[n] = reglas[n], reglas[r]
        self._poner_reglas(reglas)
        self.t_reglas.selectRow(n)

    def _refrescar_tiendas(self):
        if getattr(self, "_refrescando", False):
            return  # la pregunta de abajo saca el foco del campo y lo vuelve a disparar
        self._refrescando = True
        try:
            self._refrescar_tiendas_()
        finally:
            self._refrescando = False

    def _refrescar_tiendas_(self):
        antes, ts = self._tiendas_antes, self._lista_tiendas()
        if ts == antes:
            return
        if self.ocupada():
            self.tiendas.setText(", ".join(antes))  # no se cambian nombres en medio de una separación
            return
        # Un nombre que desapareció y uno nuevo que apareció es un cambio de nombre: se renombra en
        # todas partes, también en lo aprendido. Solo cambiar el orden no mueve nada. Si no se puede
        # saber a qué nombre nuevo corresponde, esas filas quedan en «elige la tienda».
        quitados = [a for a in antes if a not in ts]
        nuevos = [n for n in ts if n not in antes]
        cambios = dict(zip(quitados, nuevos)) if len(quitados) == len(nuevos) else {}
        if len(cambios) > 1:
            # varios nombres a la vez: no se puede saber cuál es cuál, se pregunta
            texto = "\n".join(f"• «{a}» pasa a llamarse «{n}»" for a, n in cambios.items())
            r = QMessageBox.question(self, NOMBRE, "Cambiaste varios nombres a la vez. ¿Es así?\n\n" + texto +
                                     "\n\nSi no, elige «No» y en cada fila vas a poder elegir la tienda.")
            if r != QMessageBox.StandardButton.Yes:
                cambios = {}
        for tabla, col, extra in ((self.t_entrena, 0, []), (self.t_reglas, 3, []), (self.t_bases, 0, []),
                                  (self.t_mapa, 1, [tienda.IGNORAR])):
            for r in range(tabla.rowCount()):
                actual = tabla.cellWidget(r, col).currentText()
                tabla.setCellWidget(r, col, self._combo(extra + ts, cambios.get(actual, actual)))
        if cambios and self.modelo is not None and set(self.modelo.tiendas) == set(antes):
            self.modelo.renombrar(cambios)
            try:
                self.modelo.guardar()
            except OSError:
                pass
            self._mostrar_modelo()
        self.decisiones_previas = {c: cambios.get(t, t) for c, t in self.decisiones_previas.items()}
        self._tiendas_antes = ts

    def _ver_valores(self):
        r = self.t_reglas.currentRow()
        campo = self.t_reglas.cellWidget(r, 0).currentText() if r >= 0 else ""
        if not campo:
            QMessageBox.information(self, NOMBRE, "Selecciona una regla para ver los valores de su campo.")
            return
        if not self.facturas:
            QMessageBox.information(self, NOMBRE, "Primero elige el Excel a separar.")
            return
        cuenta: dict[str, int] = {}
        for fac in self.facturas:
            val = fac.campos.get(campo, "") or "(vacío)"
            cuenta[val] = cuenta.get(val, 0) + 1
        top = sorted(cuenta.items(), key=lambda x: -x[1])[:30]
        texto = "\n".join(f"{n:>6}  {val[:90]}" for val, n in top)
        extra = f"\n… y {len(cuenta) - 30} valores más" if len(cuenta) > 30 else ""
        QMessageBox.information(self, NOMBRE, f"Valores de «{campo}» ({len(cuenta)} distintos):\n\n{texto}{extra}")

    # ------------------------------------------------------------ archivos
    def _elegir_entrada(self):
        r, _ = QFileDialog.getOpenFileName(self, "Excel del proceso automático a separar", "", "Excel (*.xlsx)")
        if r:
            self.entrada.setText(r)
            base, _ = os.path.splitext(r)
            self.salida.setText(base + "_por_tienda.xlsx")
            self._cargar_reporte()

    def _elegir_salida(self):
        r, _ = QFileDialog.getSaveFileName(self, "Guardar resultado", self.salida.text(), "Excel (*.xlsx)")
        if r:
            self.salida.setText(r if r.lower().endswith(".xlsx") else r + ".xlsx")

    def _cargar_reporte(self):
        ruta = self.entrada.text()
        if not os.path.isfile(ruta):
            return
        try:
            lectura: dict = {}
            self.facturas = tienda.leer_reporte(ruta, lectura)
            self.con_error = lectura["con_error"]
        except Exception as e:  # noqa: BLE001
            self.facturas = []
            self.info.setText("✗ " + str(e))
            return
        self.campos = tienda.campos_disponibles(self.facturas) or list(tienda.CAMPOS_BASE)
        combos: dict[str, int] = {}
        for fac in self.facturas:
            k = fac.campos.get("Establecimiento-Punto", "")
            combos[k] = combos.get(k, 0) + 1
        no_fact = sum(1 for fac in self.facturas if not fac.es_factura)
        detalle = ", ".join(f"{k} ({n})" for k, n in sorted(combos.items()))
        otros = f" · {no_fact} no son facturas (notas de crédito, etc.): no cuentan como salida" if no_fact else ""
        fallidas = f" · ⚠ {self.con_error} con error, no se incluyen" if self.con_error else ""
        self.info.setText(f"{len(self.facturas)} documentos · establecimiento-caja: {detalle}{otros}{fallidas}")
        self._poner_reglas(self._reglas_de_tabla())

    def _elegir_productos(self):
        r, _ = QFileDialog.getOpenFileName(self, "Base de productos", "", "Tablas (*.xlsx *.xlsm *.csv *.txt)")
        if r:
            self.prod_ruta.setText(r)
            self._cargar_columnas_prod()

    def _cargar_columnas_prod(self, codigo="", col_tienda="", hoja=None, cambiar_hoja=True):
        ruta = self.prod_ruta.text()
        try:
            if cambiar_hoja:
                self.prod_hoja.blockSignals(True)
                try:
                    self.prod_hoja.clear()
                    nombres = tienda.hojas(ruta)
                    self.prod_hoja.addItems(nombres)
                    self.prod_hoja.setEnabled(len(nombres) > 1)
                    if hoja and hoja in nombres:
                        self.prod_hoja.setCurrentText(hoja)
                    elif nombres:
                        # la primera hoja con encabezados reconocibles (la que leería sin elegir)
                        cols0 = tienda.columnas_productos(ruta)
                        for h in nombres:
                            try:
                                if tienda.columnas_productos(ruta, h) == cols0:
                                    self.prod_hoja.setCurrentText(h)
                                    break
                            except ValueError:
                                continue  # hoja vacía o portada
                finally:
                    self.prod_hoja.blockSignals(False)
            cols = tienda.columnas_productos(ruta, self.prod_hoja.currentText())
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, NOMBRE, f"No se pudo leer la base de productos:\n{e}")
            return
        self.c_usar_prod.setChecked(True)
        for combo, actual, pistas in ((self.prod_codigo, codigo, ("COD",)),
                                      (self.prod_tienda, col_tienda, ("SUC", "TIENDA", "DEPOS", "LOCAL"))):
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(cols)
            elegido = actual if actual in cols else next(
                (c for c in cols if any(p in c.upper() for p in pistas)), cols[0] if cols else "")
            combo.setCurrentText(elegido)
            combo.blockSignals(False)
        self._cargar_valores_prod()

    def _cargar_valores_prod(self):
        if not os.path.isfile(self.prod_ruta.text()) or not self.prod_tienda.currentText():
            return
        try:
            valores = tienda.valores_columna(self.prod_ruta.text(), self.prod_tienda.currentText(),
                                             hoja=self.prod_hoja.currentText())
        except Exception:  # noqa: BLE001
            return
        previo = self._mapa_de_tabla() or self.cfg.productos_mapa
        self.t_mapa.setRowCount(0)
        ts = self._lista_tiendas()
        for val in valores:
            r = self.t_mapa.rowCount()
            self.t_mapa.insertRow(r)
            item = QTableWidgetItem(val)
            item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.t_mapa.setItem(r, 0, item)
            sugerida = previo.get(val) or tienda.IGNORAR
            self.t_mapa.setCellWidget(r, 1, self._combo([tienda.IGNORAR] + ts, sugerida))

    def _mapa_de_tabla(self) -> dict:
        return {self.t_mapa.item(r, 0).text(): self.t_mapa.cellWidget(r, 1).currentText()
                for r in range(self.t_mapa.rowCount())}

    def _poner_productos(self):
        for t, rutas in self.cfg.productos_por_tienda.items():
            for ruta in rutas:
                self._fila_base(t, ruta)
        self.prod_ruta.setText(self.cfg.productos_ruta)
        if os.path.isfile(self.cfg.productos_ruta):
            self._cargar_columnas_prod(self.cfg.productos_col_codigo, self.cfg.productos_col_tienda,
                                       hoja=self.cfg.productos_hoja)
        self.c_usar_prod.setChecked(self.cfg.usar_productos)

    # ------------------------------------------------------------ separar
    def _config_actual(self):
        return tienda.ConfigTiendas(
            tiendas=self._lista_tiendas(),
            reglas=self._reglas_de_tabla(),
            usar_productos=self.c_usar_prod.isChecked(),
            productos_ruta=self.prod_ruta.text(),
            productos_col_codigo=self.prod_codigo.currentText(),
            productos_hoja=self.prod_hoja.currentText(),
            productos_col_tienda=self.prod_tienda.currentText(),
            productos_mapa=self._mapa_de_tabla(),
            productos_por_tienda=self._bases_de_tabla(),
            entrenamiento=self._archivos_entrenamiento(),
            umbral=self.umbral.value(),
            aprender_decisiones=self.c_aprender.isChecked(),
        )

    def _comprobar(self):
        if not self.facturas:
            if not os.path.isfile(self.entrada.text()):
                self._elegir_entrada()
            else:
                self._cargar_reporte()
            if not self.facturas:
                return
        self._refrescar_tiendas()
        falta = self._sin_elegir()
        if falta:
            QMessageBox.warning(self, NOMBRE, falta)
            return
        cfg = self._config_actual()
        for i, r in enumerate(cfg.reglas, 1):
            err = tienda.validar_regla(r)
            if err:
                QMessageBox.warning(self, NOMBRE, f"Regla {i}: {err}")
                self.tabs.setCurrentIndex(1)
                return
        if cfg.usar_productos:
            rutas = [r for rs in cfg.productos_por_tienda.values() for r in rs]
            if cfg.productos_ruta:
                rutas.append(cfg.productos_ruta)
            perdidas = [r for r in rutas if not os.path.isfile(r)]
            sin_base = [t for t in cfg.tiendas if t not in cfg.productos_por_tienda]
            falta = ""
            if not rutas:
                falta = "Agrega la base de productos de cada tienda o desmarca su uso."
            elif perdidas:
                falta = "No encuentro esta base de productos (¿se movió o se borró?):\n" + "\n".join(perdidas)
            elif sin_base and not cfg.productos_ruta:
                # con la base de una sola tienda, todo lo compartido iría a esa tienda por error
                falta = f"Falta la base de productos de: {', '.join(sin_base)}. Hacen falta las de todas las tiendas."
            if falta:
                QMessageBox.warning(self, NOMBRE, falta)
                self.tabs.setCurrentIndex(2)
                return
        if self.modelo is None and not cfg.reglas and not cfg.usar_productos:
            QMessageBox.warning(self, NOMBRE, "El robot todavía no sabe distinguir las tiendas: agrega la base de "
                                              "productos de cada una, o los archivos de este mes y toca «Aprender».")
            self.tabs.setCurrentIndex(0)
            return
        if self.modelo is not None and set(self.modelo.tiendas) != set(cfg.tiendas):
            QMessageBox.warning(self, NOMBRE, "Cambiaste los nombres de las tiendas: vuelve a tocar «Aprender».")
            self.tabs.setCurrentIndex(0)
            return
        if not self.salida.text().lower().endswith(".xlsx"):
            QMessageBox.warning(self, NOMBRE, "El archivo de salida debe terminar en .xlsx")
            return
        try:
            tienda.guardar_config(cfg)
        except OSError:
            pass
        self.cfg = cfg
        self.b_comprobar.setEnabled(False)
        self.b_abrir.setEnabled(False)
        self.estado.setText("Separando por tienda…")
        facturas, modelo = self.facturas, self.modelo
        self.cancelar.clear()
        self.tiendas.setEnabled(False)  # los nombres no cambian hasta que termine
        self.corrida += 1
        n = self.corrida

        def tarea():
            try:
                productos = (tienda.cargar_productos(cfg, tienda.codigos_vendidos(facturas))
                             if cfg.usar_productos else None)
                cob = tienda.cobertura(facturas, productos, cfg.tiendas) if productos is not None else None
                catalogos = tienda.cargar_catalogos(cfg) if cfg.usar_productos else {}
                datos = (n, tienda.clasificar_con_modelo(facturas, cfg, modelo, productos), cob, catalogos)
                senal = self.senales.clasificado
            except Exception as e:  # noqa: BLE001
                datos, senal = (n, str(e)), self.senales.error
            try:
                senal.emit(datos)
            except RuntimeError:
                pass  # la aplicación ya se cerró

        self.hilo = threading.Thread(target=tarea, daemon=True)
        self.hilo.start()

    def _revisar(self, datos):
        n, resultados, cobertura, catalogos = datos
        if n != self.corrida:
            return  # corrida vieja (la ventana se cerró o se empezó otra)
        flojas = [t for t, k in cobertura["por_tienda"].items() if k < 0.05 * cobertura["total"]] if cobertura else []
        if flojas:
            r = QMessageBox.question(
                self, NOMBRE, f"⚠ Casi ningún producto vendido está en la base de: {', '.join(flojas)}.\n\n"
                "Puede que la base use otro código que las facturas o esté incompleta. Si es así, sus facturas "
                "podrían ir a la otra tienda por error.\n\n¿Seguir igual?")
            if n != self.corrida:
                return
            if r != QMessageBox.StandardButton.Yes:
                self.b_comprobar.setEnabled(True)
                self.tiendas.setEnabled(True)
                self.estado.setText("Cancelado: no se generó el Excel.")
                return
        dudosas = [r for r in resultados if r.revisar]
        manuales, decisiones = 0, {}
        if dudosas:
            dlg = DialogoRevision(self, dudosas, self.cfg.tiendas, self.decisiones_previas)
            if dlg.exec() != QDialog.DialogCode.Accepted or n != self.corrida:
                self.b_comprobar.setEnabled(True)
                self.tiendas.setEnabled(True)
                self.estado.setText("Cancelado: no se generó el Excel.")
                return
            decisiones = dlg.decisiones()
            # se recuerdan por si el Excel no se puede guardar y hay que repetir; lo que volviste
            # a dejar «sin decidir» se olvida
            for r in dudosas:
                if r.factura.cdc in decisiones:
                    self.decisiones_previas[r.factura.cdc] = decisiones[r.factura.cdc]
                else:
                    self.decisiones_previas.pop(r.factura.cdc, None)
            manuales = tienda.aplicar_decisiones(resultados, decisiones)
        salida, tiendas = self.salida.text(), self.cfg.tiendas

        def tarea():
            try:
                tienda.verificar_escribibles([salida] + [tienda.nombre_por_tienda(salida, t) for t in tiendas])
                tienda.escribir_salida(resultados, salida, tiendas)
                barras: dict = {}
                por_tienda = tienda.escribir_por_tienda(resultados, salida, tiendas, catalogos, barras)
                datos = (n, (tienda.resumen(resultados, tiendas), len(dudosas), manuales, resultados, decisiones,
                             por_tienda, cobertura, barras))
                senal = self.senales.listo
            except Exception as e:  # noqa: BLE001
                datos, senal = (n, str(e)), self.senales.error
            try:
                senal.emit(datos)
            except RuntimeError:
                pass  # la aplicación ya se cerró

        self.hilo = threading.Thread(target=tarea, daemon=True)
        self.hilo.start()

    def _listo(self, datos):
        n, (cuenta, dudosas, manuales, resultados, decisiones, por_tienda, cobertura, barras) = datos
        if n != self.corrida:
            return
        # Se aprende recién cuando el Excel quedó guardado (cada CDC una sola vez).
        if decisiones and self.c_aprender.isChecked() and self.modelo is not None:
            antes = dict(self.modelo.aprendidas)
            tienda.aplicar_decisiones(resultados, decisiones, self.modelo)
            if self.modelo.aprendidas != antes:
                try:
                    self.modelo.guardar()
                except OSError:
                    pass
                self._mostrar_modelo()
        self.b_comprobar.setEnabled(True)
        self.tiendas.setEnabled(True)
        self.b_abrir.setEnabled(os.path.isfile(self.salida.text()))
        self.b_carpeta.setEnabled(True)
        partes = " · ".join(f"{t}: {n}" for t, n in cuenta.items())
        self.estado.setText(f"Terminado. {partes}")
        texto = f"Listo.\n\n{partes}\n\nUn Excel por tienda para el RPA:\n"
        texto += "\n".join(f"• {t}: {os.path.basename(r)}" for t, r in por_tienda.items())
        if barras:
            texto += "\n\nCon código de barras:\n" + "\n".join(
                f"• {t}: {con:g} de {con + sin:g} unidades" for t, (con, sin) in barras.items())
            if any(sin for _, sin in barras.values()):
                texto += "\nEl resto está en la hoja «Falta talle»: el robot de Sisplan te pregunta el talle al final."
        if dudosas:
            texto += f"\n\nEl robot dudó en {dudosas} factura(s); decidiste {manuales}."
        if cuenta.get(tienda.SIN_DETERMINAR):
            texto += (f"\n\n⚠ {cuenta[tienda.SIN_DETERMINAR]} quedaron sin tienda: no están en ninguno de los dos "
                      f"archivos. Están en la hoja «Revisar a mano» de {os.path.basename(self.salida.text())}.")
        if self.con_error:
            texto += (f"\n\n⚠ {self.con_error} factura(s) no se pudieron consultar en el proceso anterior (Estado "
                      "«Error») y no están en ningún archivo.")
        if cobertura and cobertura["total"]:
            total, hay, comp = cobertura["total"], cobertura["encontrados"], cobertura["compartidos"]
            texto += f"\n\nBases de productos: {hay} de {total} productos vendidos están en ellas; {comp} en más de una."
            if hay < total * 0.5:
                texto += ("\n⚠ Falta más de la mitad: puede que la base use otro código (p. ej. el de barras) "
                          "que el de las facturas.")
            elif comp > hay * 0.5:
                texto += "\n⚠ Más de la mitad está en más de una tienda: las bases solas distinguen poco."
        QMessageBox.information(self, NOMBRE, texto)

    def _error(self, datos):
        n, msg = datos
        if n != self.corrida:
            return
        self.b_comprobar.setEnabled(True)
        self.tiendas.setEnabled(True)
        self.estado.setText("Error.")
        extra = ""
        if self.decisiones_previas:
            extra = "\n\nTus decisiones quedaron guardadas: al volver a tocar «Separar por tienda» aparecen ya elegidas."
        if "Permission" in msg or "denegado" in msg.lower():
            extra = "\n\n¿Está abierto el Excel de salida? Ciérralo y vuelve a intentar." + extra
        QMessageBox.critical(self, NOMBRE, msg + extra)

    def ocupada(self) -> bool:
        # desde que se toca «Separar» hasta que el Excel queda escrito (o falla)
        return not self.b_comprobar.isEnabled() or bool(self.hilo and self.hilo.is_alive())

    def closeEvent(self, ev):
        if not self.ocupada():
            self._refrescar_tiendas()  # nombres escritos y todavía sin confirmar
        if self.ocupada():
            if not self.cancelar.is_set():
                r = QMessageBox.question(self, NOMBRE, "Todavía está separando por tienda. ¿Cerrar igual? "
                                                       "Lo que todavía no terminó se descarta.")
                if r != QMessageBox.StandardButton.Yes:
                    ev.ignore()
                    return
            self.corrida += 1  # lo que termine después se descarta
            self.b_comprobar.setEnabled(True)
            self.tiendas.setEnabled(True)
        try:
            tienda.guardar_config(self._config_actual())
        except OSError:
            pass
        ev.accept()


def _norm_palabras(texto: str) -> list[str]:
    """Palabras distintivas del nombre de una tienda, para reconocerla en un nombre de archivo."""
    comunes = {"NEW", "YORK", "NY", "STORE", "TIENDA", "LA", "EL", "DE"}
    ws = [w for w in tienda._norm(texto).split() if len(w) >= 3]
    propias = [w for w in ws if w not in comunes]
    return propias or ws


# =====================================================================
#  Ventana principal
# =====================================================================
class BuscadorUpdate(QObject):
    resultado = pyqtSignal(object, bool)
    descarga = pyqtSignal(int)
    listo = pyqtSignal(str)
    error = pyqtSignal(str)


class _SenalesSisplan(QObject):
    log = pyqtSignal(str)
    estado = pyqtSignal(str)
    progreso = pyqtSignal(int, int)
    fin = pyqtSignal(str)
    error = pyqtSignal(str)


class DialogoTalles(QDialog):
    """Ventas de las que el robot no sabe el talle: la persona elige, una fila por unidad."""

    def __init__(self, padre, dudas, registro):
        super().__init__(padre)
        self.setWindowTitle(f"Elegir el talle de las ventas dudosas — {NOMBRE}")
        self.resize(1100, 620)
        firmes, antes = registro.unidades_firmes(), registro.eleccion()
        self.unidades = [(d, u) for d in dudas for u in d.unidades if u not in firmes]
        a_mano = [d for d in dudas if not d.opciones]
        v = QVBoxLayout(self)
        t = QLabel(f"La factura no dice qué talle se vendió en {len(self.unidades)} unidad(es). Elige el talle de las que sepas; "
                   "las que dejes «sin elegir» no se cargan y puedes volver después." +
                   (f" Otros {len(a_mano)} producto(s) no tienen un BARRACLI para elegir: están en el Excel, hoja «Falta "
                    "talle», para cargar a mano." if a_mano else ""))
        t.setWordWrap(True)
        v.addWidget(t)
        self.tabla = QTableWidget(len(self.unidades), 5)
        self.tabla.setHorizontalHeaderLabels(["Código", "Descripción", "Nros. de factura", "Por qué", "Talle vendido"])
        hh = self.tabla.horizontalHeader()
        for i, ancho in enumerate((130, 270, 160, 190)):
            self.tabla.setColumnWidth(i, ancho)
        hh.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.combos = []
        for fila, (d, u) in enumerate(self.unidades):
            for col, texto in enumerate((d.codigo, d.descripcion, ", ".join(d.facturas), d.motivo)):
                it = QTableWidgetItem(texto)
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                it.setToolTip(texto)
                self.tabla.setItem(fila, col, it)
            c = ComboSinRueda()
            c.addItem("(sin elegir)", "")
            for o in d.opciones:
                c.addItem(f"{o.talle} · {o.color} · stock {o.stock or '?'} · {o.barra}", o.barra)
            c.setCurrentIndex(max(0, c.findData(antes.get(u, ""))))
            self.tabla.setCellWidget(fila, 4, c)
            self.combos.append(c)
        v.addWidget(self.tabla, 1)
        h = QHBoxLayout()
        b = QPushButton("Marcar los que tienen un solo talle en stock")
        b.setToolTip("Puede fallar si se vendió otro talle que ya se agotó.")
        b.clicked.connect(self._unicos)
        h.addWidget(b)
        h.addStretch()
        no = QPushButton("Cancelar")
        no.clicked.connect(self.reject)
        si = QPushButton("Guardar elección")
        si.setObjectName("primario")
        si.clicked.connect(self._aceptar)
        h.addWidget(no)
        h.addWidget(si)
        v.addLayout(h)

    def _unicos(self):
        for c in self.combos:
            if c.count() == 2:
                c.setCurrentIndex(1)

    def eleccion(self) -> dict:
        return {u: c.currentData() for (_, u), c in zip(self.unidades, self.combos) if c.currentData()}

    def _aceptar(self):
        cuenta: dict[str, int] = {}
        for b in self.eleccion().values():
            cuenta[b] = cuenta.get(b, 0) + 1
        stock = {o.barra: o for d, _ in self.unidades for o in d.opciones}
        pasados = []
        for b, n in cuenta.items():
            try:
                if n > float(stock[b].stock.replace(",", ".")):
                    pasados.append(f"• {stock[b].codigo} talle {stock[b].talle}: elegiste {n}, stock {stock[b].stock}")
            except ValueError:
                pass
        if pasados and QMessageBox.question(self, NOMBRE, "Elegiste más unidades que las que hay en stock:\n\n" +
                                            "\n".join(pasados[:10]) + "\n\n¿Guardar igual?") != QMessageBox.StandardButton.Yes:
            return
        self.accept()


class VentanaSisplan(Emergentes, QMainWindow):
    titulo = "Salida de inventario (Sisplan)"
    descripcion = ("RPA: carga en Sisplan Web la salida manual de una tienda, con la cantidad y el código de barras de cada "
                   "talle. Tú inicias sesión y confirmas. El robot no guarda: al final revisas la lista y tocas «Gravar».")

    def __init__(self, principal):
        super().__init__()
        self.principal = principal
        self.setWindowTitle(f"{self.titulo} — {NOMBRE}")
        tema.tamano(self, 920, 800)
        self.cancelar = threading.Event()
        self.armar_emergentes()
        self.hilo: threading.Thread | None = None
        self.robot = None
        self.filas: list = []      # seguras + las que eligió la persona
        self.seguras: list = []
        self.dudas: list = []
        self.registro = None
        self.senales = s = _SenalesSisplan()
        s.log.connect(lambda m: self.log.appendPlainText(m))
        s.estado.connect(lambda m: self.estado.setText(m))
        s.progreso.connect(self._progreso)
        s.fin.connect(self._fin)
        s.error.connect(self._error)

        central = QWidget()
        self.setCentralWidget(central)
        lay = tema.armar(central, self.titulo, self.descripcion)

        self.g_datos = QGroupBox("Datos de la salida")
        f = QFormLayout(self.g_datos)
        self.excel = QLineEdit()
        self.excel.setReadOnly(True)
        self.excel.setPlaceholderText("Excel de UNA tienda, hecho con el Comprobador de tienda")
        f.addRow("Excel de la tienda:", VentanaProceso._con_boton(self.excel, self._elegir_excel))
        self.info = QLabel("")
        self.info.setObjectName("subtitulo")
        self.info.setWordWrap(True)
        f.addRow("", self.info)
        self.documento = QLineEdit()
        self.documento.setPlaceholderText("Número de documento para esta salida")
        f.addRow("Documento:", self.documento)
        self.fecha = QDateEdit(QDate.currentDate())
        self.fecha.setCalendarPopup(True)
        self.fecha.setDisplayFormat("dd/MM/yyyy")
        f.addRow("Fecha del movimiento:", self.fecha)
        self.tipo = ComboSinRueda()
        for k, v in sisplan_web.TIPOS_SAIDA.items():
            self.tipo.addItem(v, k)
        f.addRow("Tipo de salida:", self.tipo)
        self.l_deposito = QLabel("—")
        f.addRow("Depósito:", self.l_deposito)
        self.maximo = QSpinBox()
        self.maximo.setRange(0, 100_000)
        self.maximo.setSpecialValueText("todas")
        self.maximo.setValue(1)
        self.maximo.setToolTip("Empieza con 1 fila para comprobar que todo sale bien. En 0 carga todas.")
        f.addRow("Cuántas filas cargar ahora:", self.maximo)
        self.azar = QCheckBox("Si la factura no dice el talle, elegir uno al azar que tenga stock")
        self.azar.setChecked(True)
        self.azar.setToolTip("Quedan marcados como «talle estimado» en el registro y en el archivo «- carga.csv».\n"
                             "El total por producto queda bien; el stock por talle puede no coincidir con el local.")
        self.azar.toggled.connect(self._cambiar_azar)
        f.addRow("", self.azar)
        fila = QWidget()
        h = QHBoxLayout(fila)
        h.setContentsMargins(0, 0, 0, 0)
        self.navegador = QComboBox()
        self.navegador.addItems(NAVEGADORES)
        h.addWidget(self.navegador)
        h.addStretch()
        f.addRow("Navegador:", fila)
        lay.addWidget(self.g_datos)

        h = QHBoxLayout()
        self.b_abrir = QPushButton("1. Abrir Sisplan")
        self.b_abrir.setObjectName("primario")
        self.b_abrir.clicked.connect(self._iniciar)
        self.b_detener = QPushButton("■  Detener")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self._detener)
        for b in (self.b_abrir, self.b_detener):
            h.addWidget(b)
        h.addStretch()
        lay.addLayout(h)
        h = QHBoxLayout()
        self.b_guarde = QPushButton("2. Ya guardé en Sisplan")
        self.b_guarde.clicked.connect(lambda: self._cerrar_carga(True))
        self.b_descarte = QPushButton("No guardé: descartar esta carga")
        self.b_descarte.clicked.connect(lambda: self._cerrar_carga(False))
        self.b_talles = QPushButton("Elegir talles dudosos…")
        self.b_talles.clicked.connect(self._elegir_talles)
        h.addWidget(self.b_guarde)
        h.addWidget(self.b_descarte)
        h.addWidget(self.b_talles)
        self.b_diag = QPushButton("Guardar diagnóstico")
        self.b_diag.setToolTip("Guarda una captura y el HTML de la pantalla de Sisplan junto al Excel, para ajustar el robot. "
                               "Puede tener datos de la empresa.")
        self.b_diag.clicked.connect(self._guardar_diagnostico)
        h.addWidget(self.b_diag)
        h.addStretch()
        lay.addLayout(h)
        self.barra = QProgressBar()
        self.barra.setValue(0)
        lay.addWidget(self.barra)
        self.estado = QLabel("Elige el Excel de la tienda.")
        self.estado.setObjectName("estado")
        self.estado.setWordWrap(True)
        lay.addWidget(self.estado)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        lay.addWidget(self.log, 1)
        self._botones()

    # ------------------------------------------------------------ archivo
    def _elegir_excel(self):
        r, _ = QFileDialog.getOpenFileName(self, "Excel de una tienda", "", "Excel (*.xlsx)")
        if r:
            self.cargar_excel(r)

    def cargar_excel(self, ruta):
        if self.registro and self.registro.sin_confirmar():
            QMessageBox.warning(self, NOMBRE, "Primero dime si guardaste en Sisplan la carga anterior (botones del paso 2).")
            return
        self.excel.clear()
        self.filas, self.seguras, self.dudas, self.registro = [], [], [], None
        try:
            filas = sisplan_web.leer_filas(ruta)
            dudas = sisplan_web.leer_dudas(ruta)
            if not filas and not any(d.opciones for d in dudas):
                raise ValueError("Este Excel no tiene nada para cargar con código de barras.")
            deps = sorted({f.deposito for f in filas} | {o.deposito for d in dudas for o in d.opciones})
            if len(deps) != 1 or deps[0] not in sisplan_web.DEPOSITOS:
                raise ValueError(f"El Excel debe ser de un solo depósito de Sisplan y tiene: {', '.join(deps) or 'ninguno'}.")
            registro = sisplan_web.Registro(filas, ruta, dudas=dudas)
        except Exception as e:  # noqa: BLE001
            self.info.setText("✗ " + str(e))
            self._botones()
            return
        self.seguras, self.dudas, self.registro = filas, dudas, registro
        self.excel.setText(ruta)
        self._aplicar_azar()
        self.l_deposito.setText(sisplan_web.DEPOSITOS[deps[0]])
        self._resumen()
        self._botones()
        if registro.sin_confirmar():
            QMessageBox.warning(self, NOMBRE, f"La última vez quedaron {registro.sin_confirmar()} fila(s) cargadas en Sisplan "
                                              "sin confirmar. Fíjate en Sisplan si esa salida se guardó y toca el botón que "
                                              "corresponda en el paso 2.")

    def _aplicar_azar(self):
        if self.azar.isChecked():
            self.registro.elegir_al_azar(self.dudas, self.seguras)
        else:
            self.registro.quitar_azar(self.dudas)
        self.filas = self.seguras + self.registro.elegidas()

    def _cambiar_azar(self):
        if self.registro:
            self._aplicar_azar()
            self._resumen()
            self._botones()

    def _pendientes(self) -> list:
        # las que Sisplan ya rechazó van al final
        return sorted((f for f in self.filas if self.registro.estado(f) not in ("cargado", "guardado")),
                      key=lambda f: self.registro.estado(f) == "omitido")

    def _resumen(self):
        guardadas = sum(self.registro.estado(f) == "guardado" for f in self.filas)
        p = self._pendientes()
        dudosas = sum(n for _, n in self.registro.sin_elegir(self.dudas))
        a_mano = sum(not d.opciones for d in self.dudas)
        azar = sum(f.estimadas for f in self.filas)
        self.info.setText(f"{len(self.filas)} talles, {sum(f.cantidad for f in self.filas)} unidades · ya guardados: "
                          f"{guardadas} · faltan: {len(p)}." +
                          (f" Talle estimado al azar: {azar} unidad(es)." if azar else "") +
                          (f" Dudosas: {dudosas} unidad(es) sin talle; las eliges al final." if dudosas else "") +
                          (f" {a_mano} producto(s) sin BARRACLI: a mano." if a_mano else ""))

    def _elegir_talles(self):
        d = DialogoTalles(self, self.dudas, self.registro)
        if d.exec() != QDialog.DialogCode.Accepted:
            return
        antes, nueva = self.registro.eleccion(), d.eleccion()
        # si la persona cambió el talle, deja de ser estimado
        azar = {u for u in self.registro.al_azar() if nueva.get(u) == antes[u]}
        self.registro.elegir(self.dudas, nueva, azar)
        self.filas = self.seguras + self.registro.elegidas()
        self._resumen()
        self._botones()
        self._exportar()
        n = len(self._pendientes())
        self.estado.setText(f"Hay {n} fila(s) listas para cargar. Toca «{self.b_abrir.text()}»." if n else "No elegiste talles.")

    def _botones(self):
        ocupada = self.ocupada()
        pendiente = bool(self.registro and self.registro.sin_confirmar())
        self.g_datos.setEnabled(not ocupada)
        # con el navegador todavía abierto se puede seguir agregando a la misma salida
        self.b_abrir.setEnabled(not ocupada and bool(self.filas) and (not pendiente or self.robot is not None))
        self.b_abrir.setText("Seguir cargando" if self.robot is not None else "1. Abrir Sisplan")
        self.b_detener.setEnabled(ocupada)
        self.b_guarde.setEnabled(pendiente and not ocupada)
        self.b_descarte.setEnabled(pendiente and not ocupada)
        firmes = self.registro.unidades_firmes() if self.registro else set()
        n = sum(u not in firmes for d in self.dudas for u in d.unidades)
        self.b_talles.setText(f"Elegir talles dudosos ({n})…" if n else "Elegir talles dudosos…")
        self.b_talles.setEnabled(bool(n) and not ocupada)
        self.b_diag.setEnabled(self.robot is not None and not ocupada)

    # ------------------------------------------------------------ proceso
    def _iniciar(self):
        if self.ocupada():
            return
        if self.robot is not None and self.robot.cerrado():
            self._soltar_navegador()
            self._botones()
            if self.registro.sin_confirmar():
                QMessageBox.warning(self, NOMBRE, "Se cerró el navegador. Fíjate si la salida se guardó y usa los botones del "
                                                  "paso 2 antes de empezar otra.")
                return
        otra = next((v for v in self.principal.ventanas.values()
                     if isinstance(v, VentanaSisplan) and v is not self and v.sin_guardar()), None)
        if otra:
            QMessageBox.warning(self, NOMBRE, f"Primero termina la salida que está abierta en «{otra.titulo}».")
            return
        # la otra ventana pudo cargar filas de este mismo Excel
        self.registro.recargar()
        self.filas = self.seguras + self.registro.elegidas()
        self._resumen()
        if self.robot is None and self.registro.sin_confirmar():
            self._botones()
            QMessageBox.warning(self, NOMBRE, "Hay filas de este Excel cargadas sin confirmar. Usa los botones del paso 2.")
            return
        doc = self.documento.text().strip()
        if not doc:
            QMessageBox.warning(self, NOMBRE, "Escribe el número de documento.")
            return
        filas = self._pendientes()
        if not filas:
            QMessageBox.information(self, NOMBRE, "No falta cargar ninguna fila de este Excel.")
            return
        rep = self.registro.repetidas(filas)
        if rep:
            ej = "\n".join(f"• {f}" for f in rep[:8])
            if QMessageBox.question(self, NOMBRE, f"⚠ {len(rep)} fila(s) tienen facturas que ya cargaste desde otro Excel:\n\n"
                                    f"{ej}\n\nSi sigues, ese stock se descuenta dos veces. ¿Seguir igual?",
                                    defaultButton=QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
                return
        if self.maximo.value():
            filas = filas[:self.maximo.value()]
        cab = sisplan_web.Cabecera(doc, filas[0].deposito, self.tipo.currentData(), fecha=self.fecha.date().toPyDate())
        self.cancelar.clear()
        self.barra.setMaximum(len(filas))
        self.barra.setValue(0)
        self.hilo = threading.Thread(target=self._tarea, daemon=True,
                                     args=(filas, cab, self.navegador.currentText()))
        self.hilo.start()
        self._botones()

    def _tarea(self, filas, cab, navegador):
        """En el hilo de trabajo."""
        s = self.senales
        nueva = False
        try:
            if self.robot is None:
                import ekuatia_web

                s.estado.emit("Abriendo el navegador…")
                self.robot = sisplan_web.SalidaManual(ekuatia_web.abrir_navegador(navegador), self._pedir, s.estado.emit,
                                                      self.cancelar.is_set)
                self.robot.abrir_login()
                nueva = True
            self._confirmar_sesion(self.robot, nueva, s.estado.emit, "empieza la carga")
            self.robot.abrir_pantalla()
            en_lista, esperadas = self.robot.lista()["total"], self.registro.sin_confirmar()
            if en_lista != esperadas and self._pedir(
                    f"La lista de Sisplan tiene {en_lista} fila(s) y el robot cargó {esperadas} en esta salida. "
                    "¿Seguir agregando a esa lista?", ["Seguir", "Detener"]) != 0:
                raise sisplan_web.Detenido("Detenido por ti.")
            for n, f in enumerate(filas, 1):
                s.estado.emit(f"Cargando {n} de {len(filas)}: {f}")
                estado, detalle = self.robot.cargar(f, cab)
                self.registro.marcar(f, estado, detalle)
                s.log.emit(f"{'✓' if estado == 'cargado' else '✗ OMITIDA'}  {f}" + (f"  ({detalle})" if detalle else ""))
                s.progreso.emit(n, len(filas))
                if self.cancelar.is_set():
                    raise sisplan_web.Detenido("Detenido por ti.")
                if estado == "cargado":
                    self.robot.revisar_lancamento()
            s.fin.emit("")
        except (sisplan_web.Detenido, core.DetenerProceso) as e:
            s.fin.emit(str(e) + self._diagnostico(str(e)))
        except Exception as e:  # noqa: BLE001
            s.error.emit(str(e).split("\n")[0][:400] + self._diagnostico("error"))

    def _diagnostico(self, motivo) -> str:
        if self.robot is None or "por ti" in motivo or "cerró" in motivo:
            return ""
        try:
            ruta = self.robot.diagnostico(os.path.dirname(self.excel.text()))
        except Exception:  # noqa: BLE001
            return ""
        return f"\n\nGuardé una captura de la pantalla para poder ajustar el robot en:\n{ruta}"

    def _guardar_diagnostico(self):
        try:
            ruta = self.robot.diagnostico(os.path.dirname(self.excel.text()))
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, NOMBRE, "No pude guardar el diagnóstico: " + str(e).split("\n")[0][:300])
            return
        self.log.appendPlainText(f"Diagnóstico guardado en {ruta}")
        QDesktopServices.openUrl(QUrl.fromLocalFile(ruta))

    def _detener(self):
        self.cancelar.set()
        self.estado.setText("Deteniendo…")

    def _progreso(self, n, total):
        self.barra.setMaximum(total)
        self.barra.setValue(n)

    def _terminar(self):
        if self.hilo:
            self.hilo.join(5)
        if self.robot is not None and self.robot.cerrado():
            self._soltar_navegador()
        self._resumen()
        self._botones()
        self._exportar()

    def _exportar(self):
        base, _ = os.path.splitext(self.excel.text())
        try:
            self.registro.exportar(self.filas, base + " - carga.csv", self.dudas)
        except OSError as e:
            self.log.appendPlainText(f"No se pudo guardar el resumen de la carga: {e}")

    def _fin(self, msg):
        self._terminar()
        n = self.registro.sin_confirmar()
        texto = (msg or "Carga terminada.") + (
            f"\n\nHay {n} fila(s) cargadas en la pantalla de Sisplan, sin guardar. Revisa la lista, toca «Gravar» en Sisplan y después "
            "«Ya guardé en Sisplan»." if n else "")
        self.estado.setText(texto.replace("\n\n", " "))
        QMessageBox.information(self, NOMBRE, texto)
        # terminó con todo lo seguro: ahora lo dudoso, sobre la misma salida
        if not msg and all(self.registro.estado(f) for f in self.filas) and self.registro.sin_elegir(self.dudas):
            self._elegir_talles()

    def _error(self, msg):
        self._terminar()
        self.estado.setText("Error.")
        self.log.appendPlainText("ERROR: " + msg)
        QMessageBox.critical(self, NOMBRE, msg + "\n\nAntes de seguir, compara la lista de Sisplan con el registro de abajo.")

    def _cerrar_carga(self, guardado):
        n = self.registro.sin_confirmar()
        texto = (f"¿Confirmas que Sisplan guardó la salida con las {n} fila(s)? No se van a volver a cargar." if guardado else
                 f"¿Confirmas que NO se guardó? Las {n} fila(s) van a quedar otra vez como pendientes. Cierra o limpia la "
                 "pantalla en Sisplan antes de empezar de nuevo.")
        if QMessageBox.question(self, NOMBRE, texto) != QMessageBox.StandardButton.Yes:
            return
        self.registro.confirmar(guardado)
        self._exportar()
        self._resumen()
        self._botones()
        self.estado.setText("Listo: esas filas quedaron como guardadas." if guardado else "Listo: esas filas quedan pendientes.")

    def _soltar_navegador(self):
        if self.robot is not None:
            self.robot.cerrar()
            self.robot = None

    def ocupada(self) -> bool:
        return bool(self.hilo and self.hilo.is_alive())

    def sin_guardar(self) -> bool:
        return self.ocupada() or bool(self.robot is not None and self.registro and self.registro.sin_confirmar())

    def closeEvent(self, ev):
        if not self.cancelar.is_set() and self.sin_guardar():
            if QMessageBox.question(self, NOMBRE, "Hay filas cargadas en Sisplan sin confirmar, o una carga en curso. Si cierras, "
                                    "también se cierra ese navegador y se pierde lo que no guardaste. ¿Cerrar igual?") \
                    != QMessageBox.StandardButton.Yes:
                ev.ignore()
                return
        self.cancelar.set()
        if self.hilo:
            self.hilo.join(5)
        self._soltar_navegador()
        self._botones()
        ev.accept()


class VentanaBarras(VentanaProceso):
    titulo = "Cargar códigos de barras (Sisplan)"
    descripcion = ("RPA: busca cada producto del pedido en Cadastros › Produto, abre «Gera Barras», escribe en BARRACLI el código "
                   "de cada talle y toca «Confirmar». Lo que no coincide no se guarda y te lo avisa al final.")
    nombre_excel = "codigos_de_barras_resultado.xlsx"
    rotulo_archivo = "Excel del pedido:"
    ayuda_archivo = "Excel con Coditm, CoditmalternativoCT y Codtal"
    filtro_archivo = "Excel o CSV (*.xlsx *.xls *.xlsm *.csv *.txt)"
    unidad = "producto"

    def armar_opciones(self, lay):
        g = QGroupBox("Opciones")
        f = QFormLayout(g)
        self.navegador = ComboSinRueda()
        self.navegador.addItems(NAVEGADORES)
        f.addRow("Navegador:", self.navegador)
        self.revisar = QCheckBox("Mostrarme el primer producto antes de tocar «Confirmar»")
        self.revisar.setChecked(True)
        f.addRow("", self.revisar)
        lay.addWidget(g)
        self.pedido: list = []
        self._leido = ""
        self.csv.textChanged.connect(self._leer_pedido)

    def _leer_pedido(self):
        ruta = self.csv.text()
        self.pedido, self._leido, self._motivo = [], "", ""
        if not os.path.isfile(ruta):
            return
        try:
            self.pedido = sisplan_produto.leer_pedido(ruta)
        except Exception as e:  # noqa: BLE001
            self._motivo = str(e)[:300]
            self.estado.setText(f"No pude leer el pedido: {self._motivo}")
            return
        self._leido = ruta
        con = sum(bool(p.avisos) for p in self.pedido)
        self.estado.setText(f"{len(self.pedido)} productos y {sum(len(p.talles) for p in self.pedido)} códigos de barras."
                            + (f" {con} producto(s) con problemas en el Excel: no se cargan." if con else ""))

    def validar_opciones(self):
        if self._leido != self.csv.text() or not self.pedido:
            raise ValueError("No pude leer el pedido. " + getattr(self, "_motivo", ""))
        if os.path.abspath(self.salida.text()) == os.path.abspath(self.csv.text()):
            raise ValueError("El resultado no puede guardarse encima del pedido.")
        self._navegador, self._revisar = self.navegador.currentText(), self.revisar.isChecked()

    def trabajar(self, t):
        import ekuatia_web

        lista = self.pedido[t.desde - 1:t.hasta]
        if not lista:
            raise ValueError("No hay productos en el rango elegido.")
        carpeta = os.path.dirname(os.path.abspath(self.salida.text()))
        t.log.emit(f"Productos a cargar: {len(lista)}")
        t.estado.emit("Abriendo el navegador…")
        robot = sisplan_produto.CargaBarras(ekuatia_web.abrir_navegador(self._navegador), self._pedir, t.estado.emit,
                                            self.cancelar.is_set)
        res, seguidos, revisar = [], 0, self._revisar
        try:
            robot.abrir_login()
            self._confirmar_sesion(robot, True, t.estado.emit, "empieza a cargar los códigos de barras")
            robot.abrir_pantalla()
            for n, p in enumerate(lista, 1):
                try:
                    estado, detalle = robot.cargar_producto(p, revisar)
                    seguidos = 0
                except (sisplan_web.Detenido, core.DetenerProceso) as e:
                    if isinstance(e, sisplan_web.Detenido) and "por ti" not in str(e) and not robot.cerrado():
                        t.log.emit("Captura para ajustar el robot: " + robot.diagnostico(carpeta))
                    raise
                except Exception as e:  # noqa: BLE001
                    if robot.cerrado():
                        raise core.DetenerProceso("Se cerró el navegador.") from e
                    estado, detalle = "Error", str(e).split("\n")[0][:300]
                    seguidos += 1
                    if seguidos == 1:
                        t.log.emit("Captura para ajustar el robot: " + robot.diagnostico(carpeta))
                revisar = revisar and estado != "Cargado"
                res.append((p, estado, detalle))
                t.progreso.emit(n, len(lista), f"{p.codigo}: {estado}" + (f" ({detalle})" if detalle else ""))
                if n % 5 == 0:
                    sisplan_produto.escribir(self.salida.text(), res)
                if seguidos == 3:
                    raise RuntimeError("Fallaron tres productos seguidos, así que me detuve. Mándame la carpeta "
                                       "«diagnostico_sisplan_…» que quedó junto al resultado.")
        except Exception as e:
            aviso = str(e).split("\n")[0][:400]
            if res:
                sisplan_produto.escribir(self.salida.text(), res)
                aviso += f"\n\nEl resultado de los {len(res)} productos ya vistos quedó en: {self.salida.text()}"
            raise RuntimeError(aviso) from e
        finally:
            robot.cerrar()
        sisplan_produto.escribir(self.salida.text(), res)
        t.fin.emit({"ok": sum(e == "Cargado" for _, e, _ in res), "ya": sum(e == "Ya estaba" for _, e, _ in res),
                    "mal": [f"{p.codigo}: {e}" + (f", {d}" if d else "") for p, e, d in res if e not in ("Cargado", "Ya estaba")]})

    def resumen(self, r):
        texto = f"Terminado. Cargados: {r['ok']} · Ya estaban: {r['ya']} · No se cargaron: {len(r['mal'])}"
        if r["mal"]:
            texto += "\n\nPara revisar:\n" + "\n".join("• " + m[:140] for m in r["mal"][:8])
            if len(r["mal"]) > 8:
                texto += f"\n… y {len(r['mal']) - 8} más"
            texto += "\n\nEstá todo en la hoja «Para revisar» del Excel."
        return texto


class Principal(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(TITULO)
        self.setFixedSize(700, 640)
        self.ventanas: dict[type, QMainWindow] = {}

        central = QWidget()
        self.setCentralWidget(central)
        lay = tema.armar(central, NOMBRE, "Facturas de SIFEN, separación por tienda y salida de inventario en Sisplan.")

        for clase, detalle in (
            (VentanaAutomatica, "Web service SIFEN con el certificado de la empresa. Sin intervención."),
            (VentanaSemiautomatica, "RPA en el navegador sobre e-Kuatia. Tú resuelves el CAPTCHA de cada factura."),
            (VentanaTiendas, "Aprende qué vende cada tienda y separa las facturas por tienda para la salida de inventario."),
            (VentanaSisplan, "RPA que carga en Sisplan Web la salida manual de cada tienda. Tú inicias sesión y guardas."),
            (VentanaBarras, "RPA que carga en cada producto el código de barras de cada talle, a partir del pedido."),
        ):
            b = tema.Opcion(clase.titulo, detalle)
            b.clicked.connect(lambda c=clase: self.abrir(c))
            lay.addWidget(b)

        lay.addStretch()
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
            threading.Thread(target=updater.limpiar, daemon=True).start()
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
        return any(v.sin_guardar() if isinstance(v, VentanaSisplan) else v.ocupada() for v in self.ventanas.values())

    def closeEvent(self, ev):
        if self._ocupada() and QMessageBox.question(self, NOMBRE, "Hay un proceso en curso o una salida sin guardar en Sisplan. ¿Cerrar de todos modos?") \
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
        if not info["url"] or not updater.puede_instalar():
            QMessageBox.information(self, NOMBRE, f"Hay una versión nueva v{info['version']}.\n"
                                                  f"Descárgala en:\n{info['pagina']}" +
                                    ("\n\nPara que se actualice sola, pasa la app a Aplicaciones." if updater.MAC else ""))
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
                self.upd.listo.emit(updater.descargar(info["url"], prog, info["sha256"]))
            except Exception as e:  # noqa: BLE001
                self.upd.error.emit(str(e))
        threading.Thread(target=tarea, daemon=True).start()

    def _instalar(self, ruta):
        self.l_version.setText(f"Versión {__version__}")
        if self._ocupada():
            QMessageBox.warning(self, NOMBRE, "Hay un proceso en curso, así que no actualicé. Cuando termine, toca «Buscar actualizaciones».")
            return
        try:
            updater.instalar_y_reiniciar(ruta)
        except Exception as e:  # noqa: BLE001 - la versión actual sigue en su lugar
            QMessageBox.critical(self, NOMBRE, f"No pude instalar la actualización: {str(e)[:300]}\n\nDescárgala a mano en:\n"
                                               f"https://github.com/{updater.REPO}/releases/latest")
            return
        QApplication.quit()

    def _error_update(self, msg):
        self.l_version.setText(f"Versión {__version__}")
        QMessageBox.critical(self, NOMBRE, "No se pudo buscar/descargar la actualización:\n" + msg)


def main():
    if len(sys.argv) == 3 and sys.argv[1] == "--instalar" and updater.es_ejecutable():  # prueba del actualizador
        updater.instalar_y_reiniciar(sys.argv[2])
        return
    app = QApplication(sys.argv)
    app.setApplicationName(NOMBRE)
    tema.aplicar(app)
    w = Principal()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
