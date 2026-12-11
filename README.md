# cjg-ganancias-copia-aconpy

Skill de Claude del estudio CJG para armar la copia **ACONPY** de los Excel de Ganancias persona humana y de liquidación de IVA de sociedades, al pasar de Holistor a Aconpy.

- `SKILL.md`: instrucciones de la skill (pasos, reglas de formato, configuración por cliente).
- `scripts/`: armado (`build_ph.py`, `common.py`, `resultado2.py`, `pj.py`), diagnóstico (`analizar.py`) y verificación (`verify.py`).
- `assets/plantilla_aconpy.xlsx`: hojas modelo.
- `automatizacion/`: herramienta que descarga el Libro IVA discriminado de Aconpy y lo carga en los Excel.

Uso rápido:

```
python scripts/analizar.py "GANANCIAS 26 CLIENTE - ACTUAL.xlsx"
CLIENTES_JSON=clientes.json python scripts/build_ph.py CLIENTE
CLIENTES_JSON=clientes.json python scripts/verify.py CLIENTE
```

Cada año: actualizar en `scripts/common.py` los parámetros de personas humanas (GNI, deducciones, topes y escala art. 94) y en `scripts/pj.py` la escala art. 73.

**No subir datos de clientes** (`clientes.json`, `config.json`, Excel, DDJJ): el repositorio es público.
