"""Proceso semiautomático: consulta pública de e-Kuatia con CAPTCHA.

Abre Edge o Chrome en la página de consultas, escribe el CDC y espera a
que la persona resuelva el CAPTCHA. Apenas está resuelto, envía la
consulta y lee la respuesta que la propia página recibe, sin raspar el HTML.
"""
from __future__ import annotations

import json
import time
import xml.etree.ElementTree as ET

import facturas_core as core

URL_CONSULTA = "https://ekuatia.set.gov.py/consultas/"
SEL_CDC = '[ng-model="principal.consultaform.cdc"]'

# Guarda la respuesta del POST /docs/documento-electronico que hace la página.
JS_HOOK = r"""
(function () {
  if (window.__ekHook) return;
  window.__ekHook = true;
  window.__ekResp = null;
  var open = XMLHttpRequest.prototype.open, send = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (m, u) { this.__ekUrl = u; return open.apply(this, arguments); };
  XMLHttpRequest.prototype.send = function () {
    var x = this;
    x.addEventListener('loadend', function () {
      if (/\/docs\/documento-electronico(\?|$)/.test(x.__ekUrl || '')) {
        window.__ekResp = { status: x.status, body: x.responseText };
      }
    });
    return send.apply(this, arguments);
  };
})();
"""

# Escribe el CDC en el campo (Angular necesita el evento 'input').
JS_PONER_CDC = r"""
var el = document.querySelector(arguments[0]);
if (!el) return false;
el.value = arguments[1];
el.dispatchEvent(new Event('input', { bubbles: true }));
el.dispatchEvent(new Event('change', { bubbles: true }));
el.scrollIntoView({ block: 'center' });
return true;
"""

# Devuelve true cuando el CAPTCHA asociado al formulario del CDC está resuelto.
JS_CAPTCHA_OK = r"""
var el = document.querySelector(arguments[0]);
var form = el && el.closest('form');
var scope = form || document;
var t = scope.querySelector('textarea[name="g-recaptcha-response"]');
return !!(t && t.value);
"""

# Hace clic en el botón de envío del formulario del CDC.
JS_ENVIAR = r"""
var el = document.querySelector(arguments[0]);
var form = el && el.closest('form');
if (!form) return false;
var b = form.querySelector('button[type="submit"], input[type="submit"]') ||
        Array.from(form.querySelectorAll('button')).find(function (x) { return /consult/i.test(x.textContent); });
if (!b) return false;
b.click();
return true;
"""


class NavegadorCerrado(core.DetenerProceso):
    pass


# ------------------------------------------------------------- JSON -> DE
def _a_xml(nombre: str, valor, padre=None):
    el = ET.Element(nombre) if padre is None else ET.SubElement(padre, nombre)
    if isinstance(valor, dict):
        for k, v in valor.items():
            if k.startswith("@"):
                el.set(k[1:], "" if v is None else str(v))
            elif k == "#text":
                el.text = str(v)
            elif isinstance(v, list):
                for item in v:
                    _a_xml(k, item, el)
            else:
                _a_xml(k, v, el)
    elif valor is not None:
        el.text = str(valor)
    return el


def parsear_respuesta(status: int, cuerpo: str, cdc: str) -> core.Factura:
    """Interpreta el JSON que devuelve /docs/documento-electronico."""
    try:
        datos = json.loads(cuerpo or "{}")
    except json.JSONDecodeError:
        datos = {}
    de = datos.get("DE") if isinstance(datos, dict) else None
    if status not in (200, 202) or not de:
        msg = (datos.get("mensaje") if isinstance(datos, dict) else None) or f"HTTP {status}"
        raise RuntimeError(f"e-Kuatia: {msg}")
    return core.parsear_de(_a_xml("DE", de), cdc)


# --------------------------------------------------------------- navegador
def abrir_navegador(preferido: str = "Edge"):
    """Abre Edge o Chrome (Selenium descarga el driver solo)."""
    from selenium import webdriver

    errores = []
    orden = ["Edge", "Chrome"] if preferido == "Edge" else ["Chrome", "Edge"]
    for nombre in orden:
        try:
            if nombre == "Edge":
                op = webdriver.EdgeOptions()
                op.add_argument("--start-maximized")
                return webdriver.Edge(options=op)
            op = webdriver.ChromeOptions()
            op.add_argument("--start-maximized")
            return webdriver.Chrome(options=op)
        except Exception as e:  # noqa: BLE001
            errores.append(f"{nombre}: {str(e).splitlines()[0][:150]}")
    raise RuntimeError("No se pudo abrir Edge ni Chrome.\n" + "\n".join(errores))


def cerrado(driver) -> bool:
    try:
        return not driver.window_handles
    except Exception:  # noqa: BLE001
        return True


class ConsultaEkuatia:
    def __init__(self, driver, espera_captcha: int = 180, avisar=lambda m: None, cancelado=lambda: False):
        self.d = driver
        self.espera = espera_captcha
        self.avisar = avisar
        self.cancelado = cancelado

    def _js(self, script, *args):
        try:
            return self.d.execute_script(script, *args)
        except Exception as e:  # noqa: BLE001
            texto = str(e).lower()
            if any(x in texto for x in ("no such window", "window already closed", "invalid session id",
                                        "disconnected", "target closed", "not connected")):
                raise NavegadorCerrado("Se cerró el navegador.") from e
            raise

    def _esperar(self, cond, segundos, paso=0.5):
        fin = time.time() + segundos
        while time.time() < fin:
            if self.cancelado():
                raise InterruptedError("Cancelado por el usuario.")
            r = cond()
            if r:
                return r
            time.sleep(paso)
        return None

    def consultar(self, cdc: str, n: int = 0, total: int = 0) -> core.Factura:
        try:
            self.d.get(URL_CONSULTA)
        except Exception as e:  # noqa: BLE001
            if "window" in str(e).lower():
                raise NavegadorCerrado("Se cerró el navegador.") from e
            raise
        if not self._esperar(lambda: self._js(f"return !!document.querySelector('{SEL_CDC}')"), 30):
            raise RuntimeError("No apareció el formulario de consulta de e-Kuatia.")
        self._js(JS_HOOK)
        self._js(JS_PONER_CDC, SEL_CDC, cdc)

        self.avisar(f"Resuelve el CAPTCHA en el navegador (factura {n} de {total})…")
        if not self._esperar(lambda: self._js(JS_CAPTCHA_OK, SEL_CDC), self.espera):
            raise TimeoutError("No se resolvió el CAPTCHA a tiempo.")
        self.avisar(f"Consultando {cdc}…")
        # La persona también puede tocar "Consultar"; si no, lo hacemos nosotros.
        time.sleep(0.4)
        if not self._js("return window.__ekResp"):
            self._js(JS_ENVIAR, SEL_CDC)
        resp = self._esperar(lambda: self._js("return window.__ekResp"), 60)
        if not resp:
            raise TimeoutError("e-Kuatia no respondió.")
        return parsear_respuesta(int(resp.get("status") or 0), resp.get("body") or "", cdc)

    def cerrar(self):
        try:
            self.d.quit()
        except Exception:  # noqa: BLE001
            pass
