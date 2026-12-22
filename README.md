# Visualizador Kardex de medicamentos

## Archivos

- `index.html`: visualizador.
- `data.csv`: fuente tabular con los campos de detalle necesarios.
- `data.json`: datos que consume el visualizador.
- `convertir_excel_a_json.py`: crea `data.json` desde un CSV o un Excel.

## Actualizar datos desde CSV

Instala Python 3.10 o posterior. Coloca el CSV como `data.csv` junto al script y ejecuta desde esa carpeta:

```text
py convertir_excel_a_json.py
```

El programa escribe `data.json` en la misma carpeta. También puedes indicar rutas explícitas:

```text
py convertir_excel_a_json.py ruta/a/data.csv -o ruta/a/data.json
```

El CSV debe contener `CLUES`, `ENTIDAD`, `TIPOLOGIA`, `UNIDAD`, `JURISDICCION`, `MUNICIPIO`, `ESTADO` y `MOTIVO`. La columna `REGIÓN OPERATIVA` es opcional. Si no está en el CSV, el conversor conserva las regiones del `data.json` existente. También conserva de ese JSON las acciones sugeridas.

## Actualizar datos desde Excel

Puedes indicar un libro con las hojas `Tabla_resumen`, `Dx_arch_clues` y `Acciones_sugeridas`:

```text
py convertir_excel_a_json.py ruta/a/data.xlsx
```

Para leer archivos Excel instala `openpyxl`:

```text
py -m pip install openpyxl
```

Si incluyes `RO_NACIONAL_2025_YUCATANact.xlsx` junto al script, el conversor cruza por `CLUES` y toma `NOM_REG` o `NOM_REGION_2025` de la hoja `DATOS`. También puedes indicar otra ruta con `--regions`.
