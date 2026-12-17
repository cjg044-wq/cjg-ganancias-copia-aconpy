# Aconpy -> Excel de Ganancias

Baja de Aconpy el **Libro IVA discriminado** (ventas y compras) de cada cliente y lo carga en
las hojas *Ventas Aconpy* / *Compras Aconpy* de su Excel de Ganancias.

## Instalación (una vez)
Se usa el Python de la app del estudio (`%LOCALAPPDATA%\EstudioCJG\venv`):

    & "$env:LOCALAPPDATA\EstudioCJG\venv\Scripts\python.exe" -m pip install -r requirements.txt
    & "$env:LOCALAPPDATA\EstudioCJG\venv\Scripts\python.exe" -m playwright install chromium

## Uso
- Doble clic en `Actualizar Ganancias (mes anterior).bat`, o:
- `python actualizar_ganancias.py 202611` (un mes) / `python actualizar_ganancias.py 202611 202612` (rango)
- `--cuit 20123456789` para un solo cliente; `--solo-cargar` para cargar libros ya bajados.

**Corre por detrás:** el navegador y Excel trabajan ocultos, no se abre ninguna ventana.
- Entra solo a Aconpy con el usuario guardado (`guardar_clave_aconpy.py`). Si no puede (sin clave guardada,
  o Aconpy pide un paso extra), abre la ventana para que ingreses a mano.
- `--ver` muestra el navegador mientras descarga.
- Si un Excel ya está abierto, carga sobre ese mismo sin cerrarlo; si está cerrado, lo abre oculto,
  carga, guarda y lo cierra. Si algo falla, lo cierra sin guardar (el backup queda igual).
- Corré el proceso una sola vez; si se repite, los comprobantes ya cargados se saltean.

## Qué hace la carga
- Reconoce el cliente por el CUIT del encabezado del libro (config.json -> clientes).
- Copia solo comprobantes (sin títulos ni totales) al final de la hoja.
- No duplica: saltea comprobantes ya cargados (tipo + número + CUIT).
- Compras: completa "Mes contable" con el mes del período.
- Guarda un backup del Excel antes de escribir y mueve los libros procesados a `Procesados`.
- Carga a través de Excel oculto (xlwings); si xlwings no está instalado, con openpyxl (Excel cerrado).
- Al guardar recalcula todo (16/12/2026): con xlwings, Excel calcula antes de guardar; con openpyxl, después de guardar abre el archivo con Excel oculto, recalcula y guarda. Así IVA mensual, Ganancias y la app muestran los totales nuevos (antes quedaban valores viejos hasta abrirlo). Si no puede, deja un AVISO en el registro: usar «Recalcular» en la app.

## Copia en formato Holistor (archivo ACTUAL)
Si el cliente tiene el bloque `holistor` en config.json, además de cargar el libro en Ventas/Compras Aconpy
lo pasa al formato de las hojas Ventas y Compras de Holistor y lo agrega en ese archivo:
- Fecha como texto, FACTURA / N/C., letra aparte, número con el mismo ancho de punto de venta que ya tiene la hoja (12 o 13 dígitos), CUIT como texto.
- Compras B y C: todo el importe como neto, sin crédito fiscal (igual que Holistor). RE, LQ, TF quedan con el nombre de Aconpy.
- Ventas B: IVA solo en deb_fiscal (como Holistor). Notas de crédito en negativo.
- Compras con varias alícuotas: una línea por alícuota (la col. V queda limpia).
- Completa las fórmulas de las columnas auxiliares copiando las de la fila anterior.
- No duplica y hace backup antes de escribir.

## Compras personales (hoja PERSONALES, 16/12/2026)
Las compras de proveedores clasificados **PERSONALES** o **NO CORRESPONDE** en `Clasif Prov` (categoría de Ganancias o de IVA)
no van a Compras: quedan en la hoja **PERSONALES** de los dos Excel (ACONPY y ACTUAL), que se crea sola la primera vez.
- Alcanza con que el proveedor esté clasificado así en uno de los dos Excel (si no coinciden, avisa).
- Si se clasifica un proveedor después de cargarlo, al volver a actualizar cualquier mes sus compras pasan de Compras a PERSONALES
  (de todos los meses; las que cargaste a mano también).
- Columna **Estado en Aconpy**: «En Aconpy» (hay que borrarla de ahí), «Eliminada», «No cargada» (nunca estuvo) o «A verificar»
  (de un mes cuyo libro no se bajó en esa corrida). Se actualiza con cada libro del mes.
- **Borrarlas de Aconpy** no se puede deshacer: se hace desde la app del estudio (Ganancias e IVA > Personales), que muestra la
  lista y pide confirmar. Sólo borra si coinciden tipo, número, proveedor, fecha y total. Por consola: `python personales.py` lista
  las pendientes; `python personales.py --borrar lista.json` borra las de la lista.
- Si se vuelven a importar de ARCA, en la actualización siguiente vuelven a «En Aconpy» y avisa.
- Si un proveedor deja de ser personal, hay que cambiar la categoría y sacar a mano sus filas de PERSONALES.

## config.json
Copiar `config.ejemplo.json` como `config.json`. Tiene datos de clientes: no se sube a GitHub.
Un bloque por cliente, con el CUIT sin guiones como clave y la ruta de su Excel.
`filas_aconpy`: hasta qué fila llegan las fórmulas de las hojas Aconpy (1.500 si no se indica); puede ser un número o `{"ventas": 20000, "compras": 6000}`.


En todos los archivos ACONPY la hoja de liquidación se llama **Ganancias** (antes llevaba el apellido del cliente).

`filas_aconpy`: hasta qué fila llegan las fórmulas de las hojas Aconpy (1.500 por defecto; 6.000 en las farmacias).
Si un mes no entra, el programa avisa y no carga nada.

En el ACTUAL (formato Holistor), si la última fila tiene el punto de venta cargado a mano, las filas nuevas llevan la fórmula estándar de punto de venta.

## Ingreso automático a Aconpy

Una sola vez, en la terminal de Windows (no desde una sesión de Claude):

    python guardar_clave_aconpy.py

Pide el mail y la clave (la clave no se ve al escribir) y los guarda en el Administrador de credenciales
de Windows como «EstudioCJG Aconpy». Desde ahí la descarga ingresa sola; si falla (clave cambiada o un paso
extra), abre la ventana para ingresar a mano. Para borrarla: `python guardar_clave_aconpy.py --borrar`.

## Desde la app del estudio

En la app (Ganancias e IVA > **Actualizar desde Aconpy**) se elige el mes (o un rango), «Solo cargar» si los libros ya
están bajados, y se actualizan todos los clientes, los elegidos o uno solo (también con el botón «Actualizar MM/AAAA» de
la ficha de cada cliente). Corre este mismo `actualizar_ganancias.py` por detrás y muestra el avance; «Detener» deja el
archivo `PARAR` en esta carpeta y la corrida corta entre un cliente y otro (lo que ya se bajó queda para «Solo cargar»).

## Carpetas de DDJJ

`Ordenar carpetas DDJJ.bat` deja las carpetas de mes de cada cliente como «MM AAAA». Muestra el plan y pide confirmar antes de renombrar.
