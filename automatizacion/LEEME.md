# Aconpy -> Excel de Ganancias

Baja de Aconpy el **Libro IVA discriminado** (ventas y compras) de cada cliente y lo carga en
las hojas *Ventas Aconpy* / *Compras Aconpy* de su Excel de Ganancias.

## Instalación (una vez)
    pip install -r requirements.txt
    playwright install chromium

## Uso
- Doble clic en `Actualizar Ganancias (mes anterior).bat`, o:
- `python actualizar_ganancias.py 202611` (un mes) / `python actualizar_ganancias.py 202611 202612` (rango)
- `--cuit <CUIT>` para un solo cliente; `--solo-cargar` para cargar libros ya bajados.

La primera vez se abre un Chrome: iniciás sesión en Aconpy y queda recordada.

## Qué hace la carga
- Reconoce el cliente por el CUIT del encabezado del libro (config.json -> clientes).
- Copia solo comprobantes (sin títulos ni totales) al final de la hoja.
- No duplica: saltea comprobantes ya cargados (tipo + número + CUIT).
- Compras: completa "Mes contable" con el mes del período.
- Guarda un backup del Excel antes de escribir y mueve los libros procesados a `Procesados`.
- Con el Excel abierto carga a través de Excel (xlwings); cerrado, con openpyxl.

## Copia en formato Holistor (archivo ACTUAL)
Si el cliente tiene el bloque `holistor` en config.json, además de cargar el libro en Ventas/Compras Aconpy
lo pasa al formato de las hojas Ventas y Compras de Holistor y lo agrega en ese archivo:
- Fecha como texto, FACTURA / N/C., letra aparte, número de 13 dígitos, CUIT como texto.
- Ventas B: IVA solo en deb_fiscal (como Holistor). Notas de crédito en negativo.
- Compras con varias alícuotas: una línea por alícuota (la col. V queda limpia).
- Completa las fórmulas de las columnas auxiliares copiando las de la fila anterior.
- No duplica y hace backup antes de escribir.

## config.json
Un bloque por cliente, con el CUIT sin guiones como clave y la ruta de su Excel.

## Configuración

Copiar `config.ejemplo.json` como `config.json` (no se sube al repositorio: tiene datos de clientes) y cargar cada cliente con su CUIT (11 dígitos) como clave.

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
archivo `PARAR` en esta carpeta (variable `CJG_PARAR`) y la corrida corta entre un cliente y otro (lo que ya se bajó
queda para «Solo cargar»).
