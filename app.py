"""Consulta e-Kuatia: interfaz gráfica para Windows.

Elige el CSV con los CDC, la fuente de los XML (SIFEN con certificado o
una carpeta de XML) y dónde guardar el Excel. El proceso corre en segundo
plano y muestra el avance.
"""
from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import facturas_core as core
import updater
from version import __version__

TITULO = f"Consulta e-Kuatia — Reporte de ítems  v{__version__}"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(TITULO)
        self.geometry("760x560")
        self.minsize(680, 500)
        self.cola: queue.Queue = queue.Queue()
        self.hilo: threading.Thread | None = None
        self.cancelar = threading.Event()

        self.csv = tk.StringVar()
        self.salida = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Documents", "reporte_facturas.xlsx"))
        self.fuente = tk.StringVar(value="sifen")
        self.cert = tk.StringVar()
        self.clave = tk.StringVar()
        self.ambiente = tk.StringVar(value="Producción")
        self.carpeta = tk.StringVar()
        self.desde = tk.StringVar(value="1")
        self.hasta = tk.StringVar(value="")
        self.estado = tk.StringVar(value="Listo.")

        self._armar()
        self._cambiar_fuente()
        self.after(150, self._leer_cola)
        if updater.es_ejecutable():
            self.after(1500, lambda: self._buscar_update(silencioso=True))

    # ------------------------------------------------------- actualizaciones
    def _buscar_update(self, silencioso=False):
        def tarea():
            try:
                self.cola.put(("update", updater.buscar_actualizacion(), silencioso))
            except Exception as e:  # noqa: BLE001 - sin internet, etc.
                if not silencioso:
                    self.cola.put(("update_error", str(e)))
        threading.Thread(target=tarea, daemon=True).start()

    def _ofrecer_update(self, info, silencioso):
        if info is None:
            if not silencioso:
                messagebox.showinfo(TITULO, f"Ya tienes la última versión (v{__version__}).")
            return
        notas = info["notas"][:800] or "(sin notas)"
        if not info["url"]:
            messagebox.showinfo(TITULO, f"Hay una versión nueva v{info['version']}, pero no tiene .exe adjunto.\n{info['pagina']}")
            return
        if not updater.es_ejecutable():
            messagebox.showinfo(TITULO, f"Hay una versión nueva v{info['version']}.\nDescárgala en:\n{info['pagina']}")
            return
        if not messagebox.askyesno(TITULO, f"Hay una versión nueva: v{info['version']} (tienes v{__version__}).\n\n"
                                           f"Novedades:\n{notas}\n\n¿Descargar e instalar ahora? La app se reiniciará."):
            return
        if self.hilo and self.hilo.is_alive():
            messagebox.showwarning(TITULO, "Espera a que termine (o cancela) la consulta en curso.")
            return
        self.b_iniciar.configure(state="disabled")
        self.estado.set("Descargando actualización…")

        def tarea():
            try:
                ruta = updater.descargar(info["url"], lambda h, t: self.cola.put(("prog", h, t or h, "")) if t else None)
                self.cola.put(("update_listo", ruta))
            except Exception as e:  # noqa: BLE001
                self.cola.put(("update_error", str(e)))
        threading.Thread(target=tarea, daemon=True).start()

    # ---------------------------------------------------------------- UI
    def _fila_archivo(self, padre, fila, etiqueta, var, accion):
        ttk.Label(padre, text=etiqueta).grid(row=fila, column=0, sticky="w", pady=3)
        ttk.Entry(padre, textvariable=var).grid(row=fila, column=1, sticky="ew", padx=6)
        b = ttk.Button(padre, text="Buscar…", command=accion)
        b.grid(row=fila, column=2)
        return b

    def _armar(self):
        pad = {"padx": 10, "pady": 6}
        marco = ttk.Frame(self, padding=8)
        marco.pack(fill="both", expand=True)

        f1 = ttk.LabelFrame(marco, text="1. Archivos", padding=8)
        f1.pack(fill="x", **pad)
        f1.columnconfigure(1, weight=1)
        self._fila_archivo(f1, 0, "CSV con CDC:", self.csv, self._elegir_csv)
        self._fila_archivo(f1, 1, "Guardar Excel en:", self.salida, self._elegir_salida)

        f2 = ttk.LabelFrame(marco, text="2. De dónde sacar el XML de cada factura", padding=8)
        f2.pack(fill="x", **pad)
        f2.columnconfigure(1, weight=1)
        ttk.Radiobutton(f2, text="Web service SIFEN (certificado de la empresa)", value="sifen",
                        variable=self.fuente, command=self._cambiar_fuente).grid(row=0, column=0, columnspan=3, sticky="w")
        self.w_sifen = [
            self._fila_archivo(f2, 1, "Certificado (.p12/.pfx):", self.cert, self._elegir_cert),
        ]
        ttk.Label(f2, text="Contraseña:").grid(row=2, column=0, sticky="w", pady=3)
        e_clave = ttk.Entry(f2, textvariable=self.clave, show="•")
        e_clave.grid(row=2, column=1, sticky="ew", padx=6)
        ttk.Label(f2, text="Ambiente:").grid(row=3, column=0, sticky="w", pady=3)
        c_amb = ttk.Combobox(f2, textvariable=self.ambiente, values=list(core.SIFEN_URLS), state="readonly", width=14)
        c_amb.grid(row=3, column=1, sticky="w", padx=6)
        self.w_sifen += [e_clave, c_amb]

        ttk.Radiobutton(f2, text="Carpeta con XML ya descargados", value="carpeta",
                        variable=self.fuente, command=self._cambiar_fuente).grid(row=4, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.w_carpeta = [self._fila_archivo(f2, 5, "Carpeta de XML:", self.carpeta, self._elegir_carpeta)]

        f3 = ttk.LabelFrame(marco, text="3. Rango (opcional, para probar con pocas)", padding=8)
        f3.pack(fill="x", **pad)
        ttk.Label(f3, text="Desde fila:").pack(side="left")
        ttk.Entry(f3, textvariable=self.desde, width=7).pack(side="left", padx=(4, 16))
        ttk.Label(f3, text="Hasta fila:").pack(side="left")
        ttk.Entry(f3, textvariable=self.hasta, width=7).pack(side="left", padx=4)
        ttk.Label(f3, text="(vacío = hasta el final)", foreground="gray").pack(side="left", padx=6)

        f4 = ttk.Frame(marco)
        f4.pack(fill="x", **pad)
        self.b_iniciar = ttk.Button(f4, text="▶  Iniciar", command=self._iniciar)
        self.b_iniciar.pack(side="left")
        self.b_cancelar = ttk.Button(f4, text="■  Cancelar", command=self.cancelar.set, state="disabled")
        self.b_cancelar.pack(side="left", padx=6)
        self.b_abrir = ttk.Button(f4, text="Abrir Excel", command=self._abrir_excel, state="disabled")
        self.b_abrir.pack(side="right")
        ttk.Button(f4, text="Buscar actualizaciones", command=self._buscar_update).pack(side="right", padx=6)

        self.barra = ttk.Progressbar(marco, mode="determinate")
        self.barra.pack(fill="x", padx=10)
        ttk.Label(marco, textvariable=self.estado).pack(anchor="w", padx=10, pady=(2, 4))

        self.log = tk.Text(marco, height=8, state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, padx=10, pady=(0, 6))

    def _cambiar_fuente(self):
        sifen = self.fuente.get() == "sifen"
        for w in self.w_sifen:
            w.configure(state=("readonly" if isinstance(w, ttk.Combobox) else "normal") if sifen else "disabled")
        for w in self.w_carpeta:
            w.configure(state="disabled" if sifen else "normal")

    def _elegir_csv(self):
        r = filedialog.askopenfilename(title="CSV con los CDC", filetypes=[("CSV", "*.csv"), ("Todos", "*.*")])
        if r:
            self.csv.set(r)

    def _elegir_salida(self):
        r = filedialog.asksaveasfilename(title="Guardar reporte", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")], initialfile="reporte_facturas.xlsx")
        if r:
            self.salida.set(r)

    def _elegir_cert(self):
        r = filedialog.askopenfilename(title="Certificado digital",
                                       filetypes=[("Certificado", "*.p12 *.pfx"), ("Todos", "*.*")])
        if r:
            self.cert.set(r)

    def _elegir_carpeta(self):
        r = filedialog.askdirectory(title="Carpeta con los XML")
        if r:
            self.carpeta.set(r)

    def _log(self, texto):
        self.log.configure(state="normal")
        self.log.insert("end", texto + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _abrir_excel(self):
        try:
            os.startfile(self.salida.get())  # type: ignore[attr-defined]  # solo Windows
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(TITULO, f"No se pudo abrir el archivo:\n{e}")

    # ------------------------------------------------------------- proceso
    def _validar(self):
        if not os.path.isfile(self.csv.get()):
            raise ValueError("Elige el archivo CSV con los CDC.")
        if not self.salida.get().lower().endswith(".xlsx"):
            raise ValueError("El reporte debe terminar en .xlsx")
        if self.fuente.get() == "sifen":
            if not os.path.isfile(self.cert.get()):
                raise ValueError("Elige el certificado .p12 / .pfx de la empresa.")
        elif not os.path.isdir(self.carpeta.get()):
            raise ValueError("Elige la carpeta con los XML.")
        desde = int(self.desde.get() or 1)
        hasta = int(self.hasta.get()) if self.hasta.get().strip() else None
        if desde < 1 or (hasta is not None and hasta < desde):
            raise ValueError("Rango de filas inválido.")
        return desde, hasta

    def _iniciar(self):
        if not os.path.isfile(self.csv.get()):
            self._elegir_csv()  # el RPA necesita el CSV: se lo pedimos al usuario
            if not os.path.isfile(self.csv.get()):
                return
        try:
            desde, hasta = self._validar()
        except ValueError as e:
            messagebox.showwarning(TITULO, str(e))
            return
        self.cancelar.clear()
        self.b_iniciar.configure(state="disabled")
        self.b_cancelar.configure(state="normal")
        self.b_abrir.configure(state="disabled")
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.hilo = threading.Thread(target=self._trabajar, args=(desde, hasta), daemon=True)
        self.hilo.start()

    def _trabajar(self, desde, hasta):
        enviar = self.cola.put
        cliente = None
        try:
            cdcs = core.leer_cdcs(self.csv.get())
            enviar(("log", f"CDC encontrados en el CSV: {len(cdcs)}"))
            cdcs = cdcs[desde - 1:hasta]
            if not cdcs:
                raise ValueError("No hay CDC en el rango elegido.")
            enviar(("log", f"Se procesarán: {len(cdcs)} (filas {desde} a {desde + len(cdcs) - 1})"))

            if self.fuente.get() == "sifen":
                cliente = core.ClienteSifen(self.cert.get(), self.clave.get(),
                                            core.SIFEN_URLS[self.ambiente.get()])
                obtener = core.obtener_desde_sifen(cliente)
                pausa = 0.3
            else:
                indice = core.indexar_carpeta_xml(self.carpeta.get())
                enviar(("log", f"XML encontrados en la carpeta: {len(indice)}"))
                obtener = core.obtener_desde_carpeta(indice)
                pausa = 0.0

            res = core.procesar(
                cdcs, obtener, self.salida.get(),
                progreso=lambda i, n, m: enviar(("prog", i, n, m)),
                cancelado=self.cancelar.is_set, pausa=pausa,
            )
            enviar(("fin", res))
        except Exception as e:  # noqa: BLE001
            enviar(("error", str(e)))
        finally:
            if cliente:
                cliente.cerrar()

    def _leer_cola(self):
        try:
            while True:
                msg = self.cola.get_nowait()
                tipo = msg[0]
                if tipo == "log":
                    self._log(msg[1])
                elif tipo == "prog":
                    _, i, n, m = msg
                    self.barra.configure(maximum=n, value=i)
                    if m:
                        self.estado.set(f"{i} de {n}")
                        self._log(m)
                    else:
                        self.estado.set(f"Descargando actualización… {i * 100 // max(n, 1)}%")
                elif tipo == "fin":
                    r = msg[1]
                    resumen = (f"Terminado. Con ítems: {r['ok']} · Sin ítems: {r['sin_items']} · "
                               f"Errores: {r['error']}")
                    self.estado.set(resumen)
                    self._log(resumen + f"\nExcel: {self.salida.get()}")
                    self._terminar(ok=True)
                    messagebox.showinfo(TITULO, resumen)
                elif tipo == "update":
                    self._ofrecer_update(msg[1], msg[2])
                elif tipo == "update_listo":
                    updater.instalar_y_reiniciar(msg[1])
                    self.destroy()
                    return
                elif tipo == "update_error":
                    self.b_iniciar.configure(state="normal")
                    self.estado.set("No se pudo actualizar.")
                    messagebox.showerror(TITULO, "No se pudo buscar/descargar la actualización:\n" + msg[1])
                elif tipo == "error":
                    self.estado.set("Error.")
                    self._log("ERROR: " + msg[1])
                    self._terminar(ok=False)
                    messagebox.showerror(TITULO, msg[1])
        except queue.Empty:
            pass
        self.after(150, self._leer_cola)

    def _terminar(self, ok):
        self.b_iniciar.configure(state="normal")
        self.b_cancelar.configure(state="disabled")
        if ok and os.path.isfile(self.salida.get()):
            self.b_abrir.configure(state="normal")


if __name__ == "__main__":
    App().mainloop()
