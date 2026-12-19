# Consulta e-Kuatia

App de Windows que toma el CSV de ventas con los **CDC** de las facturas electrónicas, obtiene el XML de cada una y genera un **Excel** con el detalle por ítem: código de producto, descripción, cantidad, precio unitario y total.

## Descargar e instalar

1. Entra a **[Releases](../../releases/latest)** y descarga `ConsultaEkuatia.exe`.
2. Ábrelo con doble clic. No necesita Python ni instalación.
   Windows SmartScreen puede avisar "aplicación no reconocida": elige *Más información → Ejecutar de todas formas*. Aparece porque el .exe no está firmado.

### Actualizaciones
Al abrirse, la app revisa si hay una Release más nueva. Si la hay, muestra las novedades y la instala con un clic: descarga el nuevo .exe, lo reemplaza y se reinicia. También puedes buscar a mano con **Buscar actualizaciones**.
> La búsqueda usa la API pública de GitHub, así que **el repositorio debe ser público** para que funcione.

## Uso

1. **CSV con CDC.** Si no lo eliges, *Iniciar* te lo pide. La app busca cualquier número de 44 dígitos, así que funciona con el CSV de Marangatu tal cual.
2. **Origen de los XML:**
   - **Web service SIFEN** (`siConsDE`): necesita el certificado digital de la empresa (`.p12`/`.pfx`) y su contraseña. La contraseña solo se usa en memoria. Los archivos temporales con la clave se borran al terminar.
   - **Carpeta con XML ya descargados**, por ejemplo exportados del sistema de facturación. Se buscan también en subcarpetas.
3. **Rango opcional** para probar con pocas facturas, por ejemplo de la fila 1 a la 3.
4. **Iniciar.** Una factura con error no detiene el proceso: queda marcada en la columna *Estado*. El Excel se guarda cada 50 facturas para no perder avance.

### Columnas del Excel
CDC · Nro. Factura · Fecha · RUC Cliente · Cliente · Código Producto · Descripción · Cantidad · Unidad · Precio Unitario · Total Ítem · Total Factura · Estado

## Publicar una versión nueva

1. Cambia `__version__` en `version.py` (por ejemplo `1.0.1`).
2. Fusiona a `main`. GitHub Actions compila el .exe en Windows y crea la Release `v1.0.1` con el .exe adjunto.
3. Las apps instaladas la detectan la próxima vez que se abran.

Cada pull request también compila el .exe y lo deja en *Actions → Artifacts* para probarlo antes de publicar.

## Desarrollo

```bat
pip install -r requirements.txt
python app.py            :: ejecutar desde el código
python tests\test_core.py
build_windows.bat        :: generar dist\ConsultaEkuatia.exe localmente
```

## Notas sobre SIFEN
- Producción: `https://sifen.set.gov.py/de/ws/consultas/consulta.wsdl` · Test: `https://sifen-test.set.gov.py/...`
- La SET puede no devolver el detalle de facturas donde la empresa del certificado no es emisora ni receptora.
- El formato de respuesta se basa en la documentación técnica de SIFEN y todavía **no se probó contra el servicio real**.
