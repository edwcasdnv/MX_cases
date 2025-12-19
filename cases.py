
import os
import pandas as pd
from openpyxl import load_workbook

# === RUTAS DE ARCHIVOS ===
DEST_FILE = r"C:\Users\EDWCAS\DNV\MX_CONSULTING - Documentos\General\Metka - BESS valuation\Hourly\Metlen-proporcionales.xlsx"
SOURCE_FILE = r"P:\PlexosMX\MEXICO\2025-10-Q3\DeliverablesMetka\METKA\Final\DNV - PML Monthly Hourly - METKA - 2025 Q3 - 3 Cases.xlsx"

# Si el archivo fuente tiene múltiples hojas, especifica aquí el nombre; si no, deja None para usar la primera
SOURCE_SHEET = None  # Ejemplo: "Hourly Data" si conoces el nombre

# === CONFIGURACIONES ===
PRIORITY_YEAR = 2026       # Primero se exporta este año
SHEET_PREFIX = "muestra-"  # Prefijo de nombre de hoja
EXCEL_ENGINE = "openpyxl"  # Motor de pandas para Excel


def read_source_dataframe(source_path: str, sheet_name=None) -> pd.DataFrame:
    """Lee el DataFrame desde el archivo fuente."""
    if not os.path.exists(source_path):
        raise FileNotFoundError(f"No se encontró el archivo fuente:\n{source_path}")

    # Leemos el archivo; si sheet_name es None, pandas usa la primera hoja
    df = pd.read_excel(source_path, sheet_name=sheet_name, engine=EXCEL_ENGINE)

    # Si el archivo tiene múltiples hojas y sheet_name=None, df será un dict; tomamos la primera hoja
    if isinstance(df, dict):
        # Toma la primera hoja del dict
        first_sheet = list(df.keys())[0]
        df = df[first_sheet]

    # Validación de la columna 'Year'
    if "Year" not in df.columns:
        raise ValueError(
            "La columna 'Year' no se encontró en el archivo fuente."
        )

    # Opcional: aseguramos tipo de 'Year' como entero si es numérico
    try:
        df["Year"] = pd.to_numeric(df["Year"], errors="coerce").astype("Int64")
    except Exception:
        pass
    return df


def write_year_sheet(dest_path: str, df_year: pd.DataFrame, year_value) -> None:
    """Escribe el DataFrame filtrado por año en una hoja 'muestra-{año}' del archivo destino.
       Si la hoja existe, la reemplaza."""
    sheet_name = f"{SHEET_PREFIX}{year_value}"

    # Carga o crea el archivo destino
    if os.path.exists(dest_path):
        wb = load_workbook(dest_path)
        # Si la hoja existe, la borramos para reemplazar
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            wb.remove(ws)
        wb.save(dest_path)

        # Escribimos anexando (mode='a') y asegurando el motor openpyxl
        with pd.ExcelWriter(dest_path, engine=EXCEL_ENGINE, mode="a", if_sheet_exists="replace") as writer:
            df_year.to_excel(writer, sheet_name=sheet_name, index=False)
    else:
        # Si no existe, lo creamos
        with pd.ExcelWriter(dest_path, engine=EXCEL_ENGINE) as writer:
            df_year.to_excel(writer, sheet_name=sheet_name, index=False)


def main():
    # Leer todo el origen
    df = read_source_dataframe(SOURCE_FILE, SOURCE_SHEET)

    # Detectar todos los años únicos (ordenados)
    # Si Year es numérico, orden natural; si es texto, orden lexicográfico
    unique_years = list(pd.unique(df["Year"]))
    # Ordenamos por año, si es posible
    try:
        unique_years_sorted = sorted(unique_years, key=lambda x: (pd.isna(x), x))
    except Exception:
        unique_years_sorted = unique_years  # fallback

    # Aseguramos que PRIORITY_YEAR vaya primero si existe
    years_to_export = []
    if PRIORITY_YEAR in unique_years_sorted:
        years_to_export.append(PRIORITY_YEAR)
        years_to_export += [y for y in unique_years_sorted if y != PRIORITY_YEAR]
    else:
        years_to_export = unique_years_sorted

    # Exportar año por año
    for y in years_to_export:
        # Filtrado robusto (maneja NaN y tipos mixtos)
        df_year = df[df["Year"] == y].copy()

        # Si no hay filas para ese año, continuamos
        if df_year.empty:
            print(f"Año {y}: sin registros. Se omite.")
            continue

        # Opcional: asegurar el orden de columnas como vienen del origen
        df_year = df_year.loc[:, df.columns]

        # Escribir al destino en hoja 'muestra-{año}'
        write_year_sheet(DEST_FILE, df_year, y)
        print(f"Escrito: hoja '{SHEET_PREFIX}{y}' con {len(df_year)} filas.")

    print("Proceso completado.")


if __name__ == "__main__":
    main()
