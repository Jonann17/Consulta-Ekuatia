# RPA NY STORE

App de Windows que toma el CSV de ventas con los **CDC** de las facturas electrónicas, obtiene el XML de cada una y genera un **Excel** con el detalle por ítem: código de producto, descripción, cantidad, precio unitario y total.

## Descargar e instalar

1. Entra a **[Releases](../../releases/latest)** y descarga `RPA_NY_STORE.exe`.
2. Ábrelo con doble clic. No necesita Python ni instalación.
   Windows SmartScreen puede avisar "aplicación no reconocida": elige *Más información → Ejecutar de todas formas*. Aparece porque el .exe no está firmado.

### En Mac (Apple Silicon: M1 o posterior)
1. Descarga `RPA_NY_STORE_Mac.zip`, ábrelo y pasa **RPA NY STORE** a *Aplicaciones*. Necesita Google Chrome.
2. La primera vez, macOS la bloquea porque no está firmada. Intenta abrirla, ve a *Ajustes del Sistema → Privacidad y seguridad* y toca **Abrir igualmente**.
3. Para que se actualice sola, tiene que estar en *Aplicaciones*.

### Actualizaciones
Al abrirse, la app revisa si hay una Release más nueva. Si la hay, muestra las novedades y la instala con un clic: descarga la nueva, reemplaza la anterior y se reinicia (en Windows y en Mac). La 1.3.1 y las anteriores no lograban reemplazarse: desde esas, descarga la nueva a mano una vez. También puedes buscar a mano con **Buscar actualizaciones**.
> La búsqueda usa la API pública de GitHub, así que **el repositorio debe ser público** para que funcione.

## Uso

La ventana principal tiene dos botones. Cada uno abre su propia ventana:

### Proceso automático (SIFEN)
No necesita intervención. Consulta cada CDC en el web service de SIFEN (`siConsDE`).
- Necesita el **certificado digital de la empresa** (`.p12`/`.pfx`) y su contraseña. La contraseña solo se usa en memoria y los archivos temporales con la clave se borran al terminar.
- También puede leer una **carpeta con XML ya descargados**, por ejemplo exportados del sistema de facturación.

### Proceso semiautomático (RPA en e-Kuatia + CAPTCHA)
No necesita certificado. Con **Selenium** maneja el **Edge o Chrome** instalado en la PC:
1. Abre la consulta pública de e-Kuatia y escribe el CDC.
2. **Tú resuelves el CAPTCHA** ("No soy un robot").
3. La app envía la consulta, lee los ítems de la respuesta de la página y pasa a la siguiente factura.

Si el CAPTCHA no se resuelve en el tiempo configurado (por defecto 180 s), esa factura queda con error y sigue con la próxima. Si cierras el navegador, el proceso se detiene y guarda lo hecho.
La primera vez, Selenium descarga el driver del navegador, así que necesita internet.

### Comprobador de tienda (NY Store / New York Performance)
Separa por tienda las facturas de un período (por ejemplo las recuperadas después del hackeo), aunque todas se hayan emitido desde la misma caja, para hacer la salida de inventario de cada tienda.
Hay dos formas de que distinga las tiendas, y se pueden usar juntas:
- **Bases de productos (si tienes una por tienda):** en la pestaña *Bases de productos* agrega el archivo de cada tienda (.xlsx o .csv con la columna de código). Si una sola tienda tiene todos los productos de la factura, va a esa tienda. Si los tienen las dos, si hay productos de una y de otra, o si alguno no está en ninguna base, no se decide solo con la base: usa lo aprendido o te pregunta. Al final dice cuántos de los productos vendidos encontró en las bases.
- **Numeración:** si cada tienda lleva su propia numeración aunque las dos usen 001-001 (por ejemplo 0001028… y 0003104… el mismo día), la app lo nota sola. Las facturas que los productos no definen van a la tienda de sus facturas vecinas, y si los productos y la numeración se contradicen, te pregunta. Necesita las bases de productos.
- **Aprender con este mes**, como se explica abajo.

1. **Aprender con este mes:** genera con el proceso automático un Excel con las facturas de este mes de cada tienda. También sirve un reporte de ventas por tienda con la columna de código. Agrégalos a cada tienda y toca *Aprender*. El robot aprende qué productos vende cada tienda y, para productos nuevos, qué tipo de artículo por las palabras de la descripción (por ejemplo «DEPORTIVO» o «RUNNING» en Performance). Además hace una prueba con 1 de cada 5 facturas de cada tienda, que no usa para aprender: dice cuánto acierta en cada tienda y cuántas asignaría solo a la tienda equivocada. Si son muchas, avisa: conviene agregar más facturas o subir la seguridad mínima.
2. **Separar por tienda:** elige el Excel del período a separar. Cada factura recibe una tienda y un **% de seguridad**.
3. **Revisión manual:** al final se abre una ventana con las facturas dudosas. Ahí eliges la tienda de cada una y, si quieres, el robot aprende también de tus decisiones (cuando el Excel quedó guardado, y cada factura una sola vez). El robot pregunta cuando:
   - no llega a la seguridad mínima (80 % por defecto);
   - ningún producto de la factura es típico de la tienda que elegiría (por ejemplo, solo productos que venden las dos);
   - los productos apuntan a una tienda pero la otra vende mucho más;
   - la factura tiene productos nunca vistos y lo conocido no alcanza por sí solo.
4. **Resultado:** un Excel con las hojas *Resumen*, *Salida NY Store* y *Salida New York Performance* (cantidad por producto, para el RPA de salida de inventario), *Facturas* (tienda, seguridad y motivo de cada una), *Detalle* y *Revisar a mano*.
5. **Un Excel por tienda para el RPA:** en la misma carpeta quedan `<resultado> - NY Store.xlsx` y `<resultado> - New York Performance.xlsx`. La primera hoja, *Salida*, tiene una fila por producto: Código, Descripción, Cantidad, Unidad y Facturas. También traen *Detalle* (cada producto de cada factura) y *Facturas*. Se suma solo lo que tiene exactamente el mismo código y unidad. Las facturas sin decidir no están en ninguno de los dos.
6. **Códigos de barras:** si las bases son el *Relatório de Estoque de Produto* de Sisplan (columnas CODIGO, TAM y BARRA28 / BARRACLI / BARRA), cada Excel trae además la hoja *Código de barras*, con una fila por talle y su BARRACLI, que es el código que se carga en Sisplan. Los talles sin BARRACLI propio van a *Falta talle*. El código de barras cambia con cada talle: el robot lo toma del código de barras o del talle que diga la factura, y nunca adivina. Lo que no puede saber queda en *Falta talle*, con los talles en stock y sus códigos.

Las notas de crédito y otros documentos que no son facturas no se cuentan como salida ni se preguntan.

**Límite a tener en cuenta:** si las dos tiendas venden muchos de los mismos productos, una factura con solo esos productos no se puede distinguir. El robot la pregunta. Igual, si una tienda vende mucho más que la otra, algunas facturas de la tienda chica pueden quedar en la grande. La prueba de *Aprender* muestra cuántas. Como opciones, hay **reglas** («campo + condición → tienda», que mandan sobre lo aprendido) y las **bases de productos**, que también pueden ser un solo archivo con una columna de tienda.
El aprendizaje y la configuración se guardan en `%APPDATA%\ConsultaEkuatia`.

### Salida de inventario en Sisplan (RPA)
Carga la hoja *Código de barras* de una tienda en *Movimentações › Produto › Saída Manual Prod.*
1. Elige el Excel de la tienda y escribe el documento. El depósito sale del Excel: NY Store usa `[0000] - SALON` y New York Performance `[0002] - SALON 02`.
2. *Abrir Sisplan*, inicia sesión en el navegador y toca *Confirmar automatización* en la ventana emergente. La app no pide ni guarda tu contraseña.
3. El robot abre la pantalla y llena la cabecera: en *Funcionário*, *Tipo saída* y *Depósito* toca la lupa, marca la opción y toca *Selecionar*. Después, por cada talle pone primero la cantidad y después el código de barras. Comprueba que cada fila aparezca en la lista; si algo no es como esperaba, pregunta.
4. Cuando termina con lo seguro, muestra las ventas de las que no sabe el talle (una fila por unidad, con los talles en stock) para que elijas. Toca *Seguir cargando* y agrega las elegidas. Con *elegir uno al azar que tenga stock* (marcado por defecto) el robot pone el talle él mismo, sin pasarse del stock, y lo anota como **talle estimado** en `… - carga.csv`: el total por producto queda bien, pero el stock por talle puede no coincidir; solo pregunta lo que no tiene stock. Las que dejes sin elegir no se cargan. También puedes abrir esa lista antes, con *Elegir talles dudosos*.
5. **El robot no guarda.** Revisa la lista, toca *Gravar* en Sisplan y después *Ya guardé en Sisplan*.

La app recuerda qué filas ya se cargaron, para no descontarlas dos veces si se corta, y avisa si una factura ya se cargó desde otro Excel. Empieza con 1 fila. Si no reconoce la pantalla, guarda una captura y el HTML junto al Excel; pueden tener datos de la empresa.

### Cargar códigos de barras en Sisplan (RPA)
1. Elige el Excel del pedido. Necesita las columnas *Coditm* (producto), *Codtal* (talle) y *CoditmalternativoCT* (código de barras).
2. Toca *Iniciar*, inicia sesión en el navegador y toca *Confirmar automatización* en la ventana emergente.
3. Por cada producto, el robot lo busca en *Cadastros › Produto*, abre *Gera Barras*, escribe cada código en *BARRACLI* y toca *Confirmar*. Después lo vuelve a abrir para comprobar que se guardó. El primero te lo muestra antes de confirmar.

Talles: `S`→`P`, `M`→`M`, `L`→`G`, `XL`→`GG`, `XS`→`PP`; `85`→`8/5`, `105`→`10/5`. Si un talle del pedido no está en Sisplan, está repetido o ya tiene otro código, el robot cierra la ventana sin guardar ese producto, lo anota en *Para revisar* y sigue. Los talles dobles (`G/GG`, `P/M`) no se tocan.

### En las dos ventanas de consulta
- **CSV con CDC.** Si no lo eliges, *Iniciar* te lo pide. Busca cualquier número de 44 dígitos, así que funciona con el CSV de Marangatu tal cual.
- **Rango opcional** para probar con pocas, por ejemplo de la fila 1 a la 3.
- Un error en una factura no detiene el proceso: queda marcado en la columna *Estado*. El Excel se guarda cada 50 facturas.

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
python app.py            :: ejecutar desde el código (interfaz PyQt6)
python tests\test_core.py
build_windows.bat        :: generar dist\RPA_NY_STORE.exe localmente
```

## Notas sobre SIFEN
- Producción: `https://sifen.set.gov.py/de/ws/consultas/consulta.wsdl` · Test: `https://sifen-test.set.gov.py/...`
- La SET puede no devolver el detalle de facturas donde la empresa del certificado no es emisora ni receptora.
- El formato de respuesta se basa en la documentación técnica de SIFEN y todavía **no se probó contra el servicio real**.
