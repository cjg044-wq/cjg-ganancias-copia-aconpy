---
name: "cjg-ganancias-copia-aconpy"
description: Arma la copia ACONPY de un Excel de Ganancias persona humana o de liquidación de IVA de sociedad del estudio (hojas Aconpy, hoja Ganancias, Resultado, F711, IVA mensual, DDJJ PJ) y la suma a la automatización aconpy_ganancias. Usar con /cjg-ganancias-copia-aconpy o al pedir la copia Aconpy de un cliente.
---

# Copia ACONPY de un cliente

Adapta el Excel de Ganancias (o de IVA de una sociedad) de un cliente al sistema nuevo Aconpy, sin tocar el original.
Es el proceso que se aplicó en dic-2026 a los clientes de Ganancias persona humana y a la primera sociedad (solo IVA).

## Reglas de Cristian (siempre)

- **Nunca modificar el original.** Se crea `<nombre> - ACONPY.xlsx` en la misma carpeta del cliente.
- **Una vez armada la copia, todo cambio va a los dos Excel** (ACTUAL y ACONPY): comprobantes, clasificación de proveedores y PERSONALES, con la misma categoría en ambos. Si el cliente no tiene ACTUAL, avisarlo.
- **Ante cualquier duda, consultar antes de aplicar.** Primero diagnóstico y preguntas, después el armado.
- No pedir ni guardar la contraseña de Aconpy.
- La hoja de liquidación se llama siempre **Ganancias** (antes tenía el apellido).
- Formato de hojas nuevas:
  - Arial 8.
  - Títulos con el formato de "Ventas Aconpy" A2 (fondo azul oscuro del tema, letra blanca, centrado, bordes finos arriba y abajo) y siempre con filtro.
  - Sin líneas de cuadrícula.
  - Alto de fila 11,25.
  - Importes con formato `_-* #,##0.00_-;\-* #,##0.00_-;_-* "-"??_-;_-@_-` y ancho 12. Si un título no entra, se acorta; no se ensancha la columna.
- La hoja de liquidación que usa Patricia conserva su formato original (solo se renombra a Ganancias).

## Qué arma

| Hoja | Contenido |
|---|---|
| Ventas Aconpy / Compras Aconpy | Libro IVA discriminado pegado desde la fila 3, con columnas auxiliares ocultas, controles en rojo y contador de errores. En Compras, la col. A es el mes contable. Comprobantes B y C de compras: todo el importe va como neto y sin crédito fiscal (igual que en Holistor); RE y LQ conservan el nombre de Aconpy |
| Ventas Hol / Compras Hol | Las de Holistor renombradas. Se recortan, las fórmulas auxiliares quedan sin errores y los valores cargados a mano se respetan |
| Resúmenes | Cada SUMIFS de IVA-IIBB-CEI, Clasif Prov y Ganancias suma Holistor + Aconpy |
| Datos | Parámetros 2026 (GNI, cargas, deducción especial, topes, escala art. 94; fuente ARCA). Cargas de familia en A32:B39. Deducción especial con **F17 = SI/NO** (SI por defecto); E17 informa los meses de autónomos/caja cargados |
| Ganancias | Escala desde Datos e impuesto por tramo. GNI, deducción especial y cargas vienen de Datos. Cuota médica con tope 5% |
| IVA mensual | Una fila por mes, con prorrateo de exentas y F931 |
| Resultado | Mensual, armado desde la hoja Ganancias, con control contra ella |
| F711 | Liquidación en orden F.711, con controles de resultado e impuesto. Anticipos y saldo a favor según la DDJJ del año anterior |
| DDJJ Ganancias PJ | Solo sociedades: resultado desde IVA y Clasif Prov, ajustes impositivos, escala art. 73, anticipos (25% + 9 × 8,33%) |
| LEEME | Detalle de cada cambio |

**Ventas sin filtro por punto de venta** (decidido por Cristian el 15/12/2026): IVA-IIBB-CEI e IVA mensual suman las ventas de todos los puntos de venta del mes (gravado = neto, exento = op. exentas). El filtro del modelo no clasificaba nada y dejaba afuera los puntos de venta nuevos. Lo hace `quitar_filtro_pv` (common.py); las celdas de punto de venta quedan solo como dato. Por eso, si el original filtraba un punto de venta, `verify.py` puede mostrar diferencias en el débito de IVA: son correctas.

Los aportes previsionales (autónomos **o caja previsional privada/profesional**) se cargan en un solo lugar:
- Estructura estándar: D. Generales filas 8-11 → Ganancias col. N.
- Estructura `resultado2`: RESULTADO 2 col. O.

## Pasos

1. **Traer el archivo.** Con las herramientas del dispositivo, listar la carpeta del cliente (`...\Clientes Actuales\<CLIENTE>\GANANCIAS\<año>`) y traer el Excel ACTUAL al contenedor. Si hay un archivo `~$...`, avisar (puede estar abierto).

2. **Diagnóstico.**
   ```
   python scripts/analizar.py <archivo>
   ```
   El script indica:
   - El modo: `estándar`, `resultado2` (RESULTADO 2) o `pj` (solo IVA, sociedad).
   - Si nombre y CUIT de Datos son de otro cliente.
   - Los rótulos que faltan.
   - El contenido de GNI, deducción especial y cargas.
   - Los PV cargados a mano, los vínculos externos y los errores.
   - Los anticipos de AJUSTE xINF, que suelen venir copiados.

3. **Consultar a Cristian** (una sola vez, todo junto), por ejemplo:
   - CUIT del cliente, si Datos no lo tiene bien. También se puede buscar en Aconpy, con la sesión iniciada por él en el navegador.
   - Si es farmacia: el prorrateo queda en el IVA mensual; si no lo es, se sacan los rótulos de farmacia.
   - Deducción especial propia (ej. `=D84`, cuarta categoría): ¿se mantiene?
   - Hoja "sueldos": ¿tiene cuarta categoría de verdad?
   - PV cargados fijo que no coinciden con el número: ¿se corrigen (`pv_fix`)? Es solo para que la col. Q quede prolija: los resúmenes ya no filtran por punto de venta.
   - Textos dentro de rangos que se suman (dan #VALOR): ¿se pasan a comentario (`nota_a_comentario`)?
   - Anticipos y saldo a favor: leer el F.711 o F.2711 del año anterior en `GANANCIAS\<año-1>`. El PDF tiene la fuente codificada: pasarlo a imagen con `pdftoppm -r 150` y leerlo.

4. **Cargar el cliente en `clientes.json`** (ver `scripts/clientes_ejemplo.json`). Campos:

   | Campo | Uso |
   |---|---|
   | `src`, `src_name`, `out` | Archivo de origen, nombre para el LEEME y salida |
   | `hoja` | Nombre actual de la hoja del cliente |
   | `renombrar_hoja` | `"Ganancias"` |
   | `modo` | `"resultado2"` o `"pj"`; omitir si es estándar |
   | `nombre_fix`, `cuit_fix`, `anio_fix` | Correcciones de Datos |
   | `farmacia` | true/false |
   | `filas_aconpy` | 1500; 6000 en farmacias |
   | `pv_fix` | Corrección del punto de venta de Ventas col. Q (solo dato) |
   | `nota_a_comentario` | ej. `{"Otros Gastos!F34": "motivo"}` |
   | `quitar_sueldos` | true si la hoja sueldos no corresponde |
   | `deduc_especial_propia` | true si se mantiene la propia |
   | `pagos` | `{anticipos, saldo_favor, fuente, nota_ant, nota_saldo}` |
   | `sin_ddjj_pj`, `cierre` | Sociedades que no cierran el 31/12: no se agrega la hoja DDJJ Ganancias PJ (calcula año calendario); `cierre` es el mes, para el LEEME |
   | `notas_leeme` | Filas extra para el LEEME, ej. `[["IVA-IIBB-CEI", "..."]]` |
   | `src_cmp` | Archivo contra el que compara `verify.py`, si `src` es una copia preparada |

5. **Armar y verificar.**
   ```
   CLIENTES_JSON=clientes.json python scripts/build_ph.py CLIENTE
   CLIENTES_JSON=clientes.json python scripts/verify.py CLIENTE
   ```
   `verify.py` recalcula con LibreOffice y compara contra el original:
   - Errores nuevos.
   - Diferencias en Ganancias e IVA-IIBB-CEI.
   - Controles de Resultado y F711.
   - IVA mensual contra los bloques.

   Diferencias normales:
   - Las que salen de la escala y deducciones 2026.
   - Los ajustes manuales dentro de los bloques de IVA.
   - Artefactos de LibreOffice que en Excel no pasan: fechas de texto (EOMONTH), o criterios texto vs. número (ej. reparto B/D con D7 vacío).

   Los demás errores nuevos hay que corregirlos.

   **Sociedad sin Excel de IVA:** armar desde un modelo vacío (planilla de otra sociedad con Ventas/Compras, Clasif Prov y valores fijos limpios) y avisarlo en `notas_leeme`. En la automatización va sin bloque `holistor`.

   **Valores de otra planilla:** `analizar.py` lista los valores fijos de IVA-IIBB-CEI. Hay modelos que traen copiados E84 y F204 (pisan las fórmulas), F115 y F145 (F931) e I209: consultar y, si corresponde, restaurar `=+E83*E79` y `=+F203*F199` y borrar el resto. El armado ya corrige solo el error de tipeo de K141 (mayo: `*5141` en vez de `*$J$20`).

   Para estructuras nuevas, adaptar `build_ph.py`, o `resultado2.py` / `pj.py` como modelo.

6. **Guardar.** Subir el ACONPY a la carpeta del cliente, con control de fecha de modificación si el archivo ya existía.

7. **Automatización.** En el `config.json` de la herramienta `aconpy_ganancias` (código en `automatizacion/` de este repositorio; el `config.json` real vive solo en el Drive del estudio), agregar el cliente con su CUIT (11 dígitos) como clave:
   ```json
   {"nombre": ..., "nombre_aconpy": ..., "excel": <ACONPY>,
    "holistor": {"excel": <ACTUAL>, "hoja_ventas": "Ventas", "hoja_compras": "Compras"},
    "filas_aconpy": 6000}
   ```
   `filas_aconpy` solo en farmacias. Actualizar la tabla del LEEME.md de esa carpeta.
   Con eso el cliente aparece solo en la app del estudio (Ganancias e IVA), que lee ese mismo config.json.

   **Cliente nuevo sin Excel previo (sociedades):** confirmar el CUIT en la constancia de ARCA o en Aconpy antes de armar (el que pasa Cristian puede ser de otro cliente). Armar desde `MODELO_VACIO` con `build_ph.py` (modo `pj`, DDJJ PJ si corresponde, preguntar el mes de cierre), guardar en `<CLIENTE>\DDJJ\<año>\<CLIENTE> LIQUIDACION IVA <año> - ACONPY.xlsx` y agregarlo al config sin bloque `holistor`.

   El config.json real tiene CUITs y nombres de clientes: nunca subirlo al repo público (en el código del repo usar CUITs de ejemplo 20123456789 / 30123456789).

   La hoja **PERSONALES** (proveedores clasificados PERSONALES o NO CORRESPONDE en Clasif Prov) la crea sola la automatización, en los dos Excel, la primera vez que hace falta: no hay que armarla a mano.

   Antes de cambiar el código de la automatización, traer la versión del Drive: es la que está en uso.

8. **Después de la primera carga desde Aconpy:** controlar que el Excel cruce con los Libros IVA (skill /cjg-control-iva-aconpy) y clasificar los proveedores nuevos (/cjg-clasificar-proveedores).

9. **Informar a Cristian** el resultado por cliente:
   - Impuesto antes y después, y el motivo.
   - Puntos para revisar (cargas de familia, aportes del año, anticipos, saldo compensado).
   - Que cada archivo tiene la hoja LEEME.

## Archivos de la skill

- `scripts/common.py`: utilidades, parámetros 2026, copia de hojas y traducción de SUMIFS.
- `scripts/build_ph.py`: armado (modos estándar, resultado2 y pj).
- `scripts/resultado2.py`, `scripts/pj.py`: partes específicas de cada modo.
- `scripts/analizar.py`: diagnóstico previo.
- `scripts/verify.py`: recálculo y comparación.
- `assets/plantilla_aconpy.xlsx`: hojas modelo "Ventas Aconpy", "Compras Aconpy" e "IVA mensual".
- `automatizacion/`: herramienta que descarga los libros de Aconpy y los carga en cada Excel (y en el ACTUAL en formato Holistor). `config.ejemplo.json` muestra el formato.

**Datos de clientes:** el repositorio es público. No subir `clientes.json`, `config.json`, Excel de clientes ni DDJJ.

**Cada año** actualizar en `common.py` los parámetros (GNI, deducciones, topes, escala art. 94) y en `pj.py` la escala art. 73, tomándolos de ARCA.
