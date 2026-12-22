#!/usr/bin/env python3
"""Build the dashboard's data.json from a nearby CSV or Excel workbook.

Default input: data.csv beside this script. Excel input is also supported when
the workbook path is supplied; that mode requires openpyxl.
"""

import argparse
import csv
import json
import unicodedata
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from zipfile import is_zipfile


SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_REGION_FILE = "RO_NACIONAL_2025_YUCATANact.xlsx"


def header_key(value):
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(char for char in text if not unicodedata.combining(char))
    return "".join(char for char in text.lower() if char.isalnum())


def clean(value):
    return "" if value is None else str(value).strip()


def find_header(headers, *candidates):
    normalized = {header_key(name): name for name in headers}
    for candidate in candidates:
        match = normalized.get(candidate)
        if match is not None:
            return match
    return None


def find_column(indices, *candidates):
    for candidate in candidates:
        if candidate in indices:
            return indices[candidate]
    return None


def read_region_map(region_path):
    if not region_path:
        return {}
    if not region_path.is_file():
        raise SystemExit(f"No se encontró el archivo de regiones: {region_path}")
    if region_path.stat().st_size == 0 or not is_zipfile(region_path):
        raise SystemExit(f"El archivo de regiones no parece un Excel válido: {region_path}")

    try:
        import openpyxl
    except ImportError as exc:
        raise SystemExit("Para cruzar el Excel de regiones instala openpyxl: py -m pip install openpyxl") from exc

    workbook = openpyxl.load_workbook(region_path, read_only=True, data_only=True)
    try:
        if "DATOS" not in workbook.sheetnames:
            raise SystemExit(f"El libro de regiones no contiene la hoja DATOS: {region_path}")
        sheet = workbook["DATOS"]
        headers = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
        normalized = [header_key(value) for value in headers]
        clues_col = find_column({key: i for i, key in enumerate(normalized)}, "clues")
        region_col = find_column({key: i for i, key in enumerate(normalized)}, "nomreg", "nomregion2025")
        if clues_col is None or region_col is None:
            raise SystemExit("La hoja DATOS debe tener las columnas CLUES y NOM_REG (o NOM_REGION_2025).")
        regions = {}
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if clues_col >= len(row) or region_col >= len(row):
                continue
            clues = clean(row[clues_col]).upper()
            region = clean(row[region_col])
            if clues and region:
                regions.setdefault(clues, region)
        return regions
    finally:
        workbook.close()


def map_regions(records, region_map):
    if region_map:
        for record in records:
            if not record.get("REGIÓN OPERATIVA"):
                record["REGIÓN OPERATIVA"] = region_map.get(record["clues"].upper(), "")


def read_csv_records(source, old_regions):
    records = []
    with source.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)
        if not reader.fieldnames:
            raise SystemExit(f"El CSV no tiene encabezados: {source}")
        fields = {
            "clues": find_header(reader.fieldnames, "clues"),
            "entidad": find_header(reader.fieldnames, "entidad"),
            "tipologia": find_header(reader.fieldnames, "tipologia", "nombredetipologia"),
            "unidad": find_header(reader.fieldnames, "unidad", "nombredelaunidad"),
            "jurisdiccion": find_header(reader.fieldnames, "jurisdiccion"),
            "municipio": find_header(reader.fieldnames, "municipio"),
            "estado": find_header(reader.fieldnames, "estado", "estatus"),
            "motivo": find_header(reader.fieldnames, "motivo"),
        }
        missing = [name for name, column in fields.items() if column is None]
        if missing:
            raise SystemExit("Faltan columnas en el CSV: " + ", ".join(missing))
        region_column = find_header(reader.fieldnames, "regionoperativa", "nomreg", "nomregion2025")
        for row in reader:
            record = {name: clean(row.get(column)) for name, column in fields.items()}
            if not record["clues"]:
                continue
            record["REGIÓN OPERATIVA"] = clean(row.get(region_column)) if region_column else old_regions.get(record["clues"].upper(), "")
            records.append(record)
    return records


def summarize_records(records):
    totals = defaultdict(lambda: {"invalido": 0, "valido": 0, "sinArchivo": 0, "total": 0})
    for record in records:
        entity = record["entidad"]
        if not entity:
            continue
        row = totals[entity]
        row["total"] += 1
        status = header_key(record["estado"])
        if status == "jsonvalido":
            row["valido"] += 1
        elif status == "jsoninvalido":
            row["invalido"] += 1
        else:
            row["sinArchivo"] += 1
    return [
        {"entidad": entity, **totals[entity]}
        for entity in sorted(totals, key=lambda name: name.casefold())
    ]


def read_excel(source, region_map):
    if source.stat().st_size == 0 or not is_zipfile(source):
        raise SystemExit(f"El archivo no parece un Excel válido o está vacío: {source}")
    try:
        import openpyxl
    except ImportError as exc:
        raise SystemExit("Para leer Excel instala openpyxl: py -m pip install openpyxl") from exc

    workbook = openpyxl.load_workbook(source, read_only=True, data_only=True)
    try:
        required_sheets = ["Tabla_resumen", "Dx_arch_clues", "Acciones_sugeridas"]
        missing = [name for name in required_sheets if name not in workbook.sheetnames]
        if missing:
            raise SystemExit("Faltan hojas en el Excel: " + ", ".join(missing))

        summary_rows = workbook["Tabla_resumen"].iter_rows(values_only=True)
        summary_headers = [header_key(value) for value in next(summary_rows, ())]
        summary_columns = {
            "entidad": "entidad",
            "sinArchivo": "sinarchivojson",
            "valido": "jsonvalido",
            "invalido": "jsoninvalido",
            "total": "total",
        }
        summary_indices = {
            key: summary_headers.index(header)
            for key, header in summary_columns.items()
            if header in summary_headers
        }
        missing_summary = [key for key in summary_columns if key not in summary_indices]
        if missing_summary:
            raise SystemExit("Faltan columnas en Tabla_resumen: " + ", ".join(missing_summary))
        summary = []
        for row in summary_rows:
            if summary_indices["entidad"] >= len(row):
                continue
            entity = clean(row[summary_indices["entidad"]])
            if entity:
                summary.append({
                    "entidad": entity,
                    "invalido": int(row[summary_indices["invalido"]] or 0),
                    "valido": int(row[summary_indices["valido"]] or 0),
                    "sinArchivo": int(row[summary_indices["sinArchivo"]] or 0),
                    "total": int(row[summary_indices["total"]] or 0),
                })

        detail_sheet = workbook["Dx_arch_clues"]
        detail_headers = [header_key(value) for value in next(detail_sheet.iter_rows(min_row=1, max_row=1, values_only=True), ())]
        details = {
            "clues": find_column({key: i for i, key in enumerate(detail_headers)}, "clues"),
            "entidad": find_column({key: i for i, key in enumerate(detail_headers)}, "entidad"),
            "tipologia": find_column({key: i for i, key in enumerate(detail_headers)}, "nombredetipologia", "tipologia"),
            "unidad": find_column({key: i for i, key in enumerate(detail_headers)}, "nombredelaunidad", "unidad"),
            "jurisdiccion": find_column({key: i for i, key in enumerate(detail_headers)}, "jurisdiccion"),
            "municipio": find_column({key: i for i, key in enumerate(detail_headers)}, "municipio"),
            "estado": find_column({key: i for i, key in enumerate(detail_headers)}, "estado", "estatus"),
            "motivo": find_column({key: i for i, key in enumerate(detail_headers)}, "motivo"),
        }
        missing_detail = [name for name, index in details.items() if index is None]
        if missing_detail:
            raise SystemExit("Faltan columnas en Dx_arch_clues: " + ", ".join(missing_detail))
        records = []
        for row in detail_sheet.iter_rows(min_row=2, values_only=True):
            if details["clues"] >= len(row):
                continue
            record = {name: clean(row[index]) if index < len(row) else "" for name, index in details.items()}
            if record["clues"]:
                record["REGIÓN OPERATIVA"] = region_map.get(record["clues"].upper(), "")
                records.append(record)

        actions = []
        for row in workbook["Acciones_sugeridas"].iter_rows(min_row=3, values_only=True):
            if len(row) >= 2 and row[0] and row[1]:
                actions.append({"motivo": clean(row[0]), "accion": clean(row[1])})
        record_entities = {header_key(record["entidad"]) for record in records if record["entidad"]}
        summary = [row for row in summary if header_key(row["entidad"]) in record_entities]
        return summary, records, actions
    finally:
        workbook.close()


def main():
    parser = argparse.ArgumentParser(description="Convierte data.csv o un libro Excel a data.json para el visualizador.")
    parser.add_argument("source", nargs="?", help="CSV o Excel de origen; por defecto busca data.csv junto al script.")
    parser.add_argument("-o", "--output", help="JSON de salida; por defecto data.json junto al archivo de origen.")
    parser.add_argument("--regions", help=f"Excel de regiones opcional (hoja DATOS; por defecto busca {DEFAULT_REGION_FILE} junto al script).")
    args = parser.parse_args()

    if args.source:
        source = Path(args.source).expanduser().resolve()
    else:
        candidates = [SCRIPT_DIR / "data.csv", SCRIPT_DIR / "data.xlsx", SCRIPT_DIR / "data.xlsm"]
        source = next((path for path in candidates if path.is_file()), candidates[0])
    if not source.is_file():
        raise SystemExit(f"No se encontró el archivo de origen: {source}. Coloca data.csv junto al script o indícalo como argumento.")
    if source.stat().st_size == 0:
        raise SystemExit(f"El archivo de origen está vacío: {source}")
    output = Path(args.output).expanduser().resolve() if args.output else source.parent / "data.json"

    prior_payload = {}
    if output.is_file() and output.stat().st_size:
        try:
            prior_payload = json.loads(output.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, UnicodeDecodeError):
            prior_payload = {}
    old_regions = {
        clean(record.get("clues")).upper(): clean(record.get("REGIÓN OPERATIVA"))
        for record in prior_payload.get("records", [])
        if record.get("clues") and record.get("REGIÓN OPERATIVA")
    }
    region_path = Path(args.regions).expanduser().resolve() if args.regions else SCRIPT_DIR / DEFAULT_REGION_FILE
    region_map = read_region_map(region_path) if region_path.is_file() else old_regions

    if source.suffix.lower() == ".csv":
        records = read_csv_records(source, old_regions)
        map_regions(records, region_map)
        summary = summarize_records(records)
        actions = prior_payload.get("actions", [])
    elif source.suffix.lower() in {".xlsx", ".xlsm"}:
        summary, records, actions = read_excel(source, region_map)
    else:
        raise SystemExit("Formato no admitido. Usa un archivo .csv, .xlsx o .xlsm.")

    payload = {
        "summary": summary,
        "records": records,
        "actions": actions,
        "meta": {
            "source": source.name,
            "generated": datetime.now().astimezone().isoformat(timespec="minutes"),
        },
    }
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(payload, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"JSON creado: {output}")
    print(f"{len(summary)} entidades, {len(records)} registros y {len(actions)} acciones.")
    print("Origen: " + str(source))


if __name__ == "__main__":
    main()
