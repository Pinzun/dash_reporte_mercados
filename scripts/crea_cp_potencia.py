# scripts/crea_cp_potencia.py
from pathlib import Path
import pandas as pd
import re

correspondencia_codigo_mes = {
    'ene25': 'ene-25',
    'feb25': 'feb-25',
    'mar25': 'mar-25',
    'abr25': 'abr-25',
    'may25': 'may-25',
    'jun25': 'jun-25',
    'jul25': 'jul-25',
    'ago25': 'ago-25',
    'sep25': 'sep-25',
    'oct25': 'oct-25',
    'nov25': 'nov-25',
    'dic25': 'dic-25',
    'ene26': 'ene-26',
    'feb26': 'feb-26',
    'mar26': 'mar-26',
    'abr26': 'abr-26',
    'may26': 'may-26',
    'jun26': 'jun-26',
}

def _mes_str_to_date(mes_str: str) -> pd.Timestamp:
    """
    Convierte strings tipo 'ene-25' a una fecha (1er día del mes) para que Excel lo reconozca.
    """
    meses = {
        "ene": 1,
        "feb": 2,
        "mar": 3,
        "abr": 4,
        "may": 5,
        "jun": 6,
        "jul": 7,
        "ago": 8,
        "sep": 9,
        "oct": 10,
        "nov": 11,
        "dic": 12,
    }
    parte_mes, parte_anio = mes_str.split("-")   # ej: 'abr', '25'
    anio = 2000 + int(parte_anio)                # '25' -> 2025
    mes = meses[parte_mes]
    return pd.Timestamp(year=anio, month=mes, day=1)

def _is_blank(value) -> bool:
    """True si el valor es NaN o string vacío/espacios."""
    if pd.isna(value):
        return True
    if isinstance(value, str) and value.strip() == "":
        return True
    return False


def _procesa_hoja_cuadro_pagos(df_raw: pd.DataFrame, nombre_mes: str) -> pd.DataFrame:
    """
    Procesa la hoja '01. CUADRO DE PAGOS ...' que tiene DOS tablas:
    - Izquierda: Empresa (col 3), Suma de Pago PF Def sin aj (col 4), Pago de PF Def (col 5)
    - Derecha:   Empresa (col 7), Paga (col 8), Recibe (col 9), Neto (col 10)

    Construye:
      - left_df:  Empresa, Suma_pago_pf_def_sin_aj, Pago_pf_def
      - right_df: Empresa, Paga, Recibe, Neto
    Luego hace un merge por Empresa y arma columnas dobles:
      blank1 | Mes_izq | Empresa_izq | Suma_pago_pf_def_sin_aj | Pago_pf_def |
      blank2 | Mes_der | Empresa_der | Paga | Recibe | Neto
    """
    nrows, _ = df_raw.shape

    # --- Tabla izquierda ---
    # Encabezados en fila 2, datos desde fila 3
    left_headers = df_raw.iloc[2, 3:6].tolist()  # cols 3,4,5
    left_df = df_raw.iloc[3:nrows, 3:6].copy()
    left_df.columns = left_headers

    # Renombrar a nombres "limpios"
    left_df = left_df.rename(columns={
        left_headers[0]: "Empresa",
        left_headers[1]: "Suma_pago_pf_def_sin_aj",
        left_headers[2]: "Pago_pf_def",
    })

    # Eliminar filas sin Empresa
    left_df = left_df[~left_df["Empresa"].apply(_is_blank)].copy()
    # Limpiar espacios en Empresa
    left_df["Empresa"] = left_df["Empresa"].astype(str).str.strip()

    # --- Tabla derecha ---
    right_headers = df_raw.iloc[2, 7:11].tolist()  # cols 7,8,9,10
    right_df = df_raw.iloc[3:nrows, 7:11].copy()
    right_df.columns = right_headers

    right_df = right_df.rename(columns={
        right_headers[0]: "Empresa",
        right_headers[1]: "Paga",
        right_headers[2]: "Recibe",
        right_headers[3]: "Neto",
    })

    right_df = right_df[~right_df["Empresa"].apply(_is_blank)].copy()
    right_df["Empresa"] = right_df["Empresa"].astype(str).str.strip()

    # --- Merge por Empresa ---
    merged = pd.merge(left_df, right_df, on="Empresa", how="outer")

    # Convertir nombre_mes ('abr-25') a fecha reconocible
    fecha_mes = _mes_str_to_date(nombre_mes)

    # --- Construir formato final con columnas dobles ---
    out = pd.DataFrame({
        "blank1": None,
        "Mes_izq": fecha_mes,
        "Empresa_izq": merged["Empresa"],

        # --- NUEVAS COLUMNAS IZQUIERDA ---
        "Suma de Pago PF ($)": None,   # columna nueva vacía

        # Renombradas
        "Suma de Pago PF Def sin aj ($)": merged["Suma_pago_pf_def_sin_aj"],
        "Pago de PF Def ($)": merged["Pago_pf_def"],

        "Reliquidación ($)": None,     # columna nueva vacía

        "blank2": None,
        "Mes_der": fecha_mes,
        "Empresa_der": merged["Empresa"],
        "Paga": merged["Paga"],
        "Recibe": merged["Recibe"],
        "Neto": merged["Neto"],
    })

    # Eliminar filas donde no haya contenido relevante
    out = out.dropna(
        how="all",
        subset=[
            "Suma de Pago PF ($)",
            "Suma de Pago PF Def sin aj ($)",
            "Pago de PF Def ($)",
            "Reliquidación ($)",
            "Paga", "Recibe", "Neto"
        ]
    )

    return out


def crea_cp_potencia(folder, output_file: str):
    folder_path = Path(folder)
    all_files = sorted(folder_path.glob("*.xlsm"))

    dict_df = {}
    df_concat_list = []

    if not all_files:
        print(f"No se encontraron archivos .xlsm en la carpeta: {folder_path}")
        return dict_df, pd.DataFrame()

    for file in all_files:
        filename = file.name
        print(f"\nProcesando archivo: {filename}")

        # Extraer código de mes desde el nombre del archivo, entre 'Pago_' y '_'
        m = re.search(r'Pago_(.+?)_', filename, flags=re.IGNORECASE)
        codigo = m.group(1) if m else None

        if not codigo:
            print("  ⚠ No se encontró un código del tipo 'Pago_xxx_' en el nombre del archivo.")
            continue

        clave = codigo.lower()
        nombre = correspondencia_codigo_mes.get(clave, codigo)
        print(f"  Código identificado: {codigo}  ->  nombre generado: {nombre}")

        # Leer el libro
        xls = pd.ExcelFile(file)

        # Buscar la hoja que empieza con "01. CUADRO DE PAGOS"
        sheet_name = next(
            (name for name in xls.sheet_names if name.startswith("01. CUADRO DE PAGOS")),
            None
        )

        if not sheet_name:
            print("  ⚠ No se encontró hoja que empiece con '01. CUADRO DE PAGOS'. Se omite este archivo.")
            continue

        # Leemos SIN encabezados para controlar nosotros la estructura
        df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        print(f"  Hoja usada: {sheet_name}")

        df_clean = _procesa_hoja_cuadro_pagos(df_raw, nombre)

        print(df_clean.head())  # Preview por consola

        dict_df[nombre] = df_clean
        df_concat_list.append(df_clean)

    # -----------------------------------------
    # UNIFICAR TODOS LOS DATAFRAMES Y EXPORTAR
    # -----------------------------------------
    if df_concat_list:
        full_df = pd.concat(df_concat_list, ignore_index=True)

        # Ordenar columnas en el orden deseado
        full_df = full_df[
            [
                "blank1",
                "Mes_izq",
                "Empresa_izq",

                # Bloque modificado
                "Suma de Pago PF ($)",
                "Suma de Pago PF Def sin aj ($)",
                "Pago de PF Def ($)",
                "Reliquidación ($)",

                "blank2",
                "Mes_der",
                "Empresa_der",
                "Paga",
                "Recibe",
                "Neto",
            ]
        ]

        # Renombrar columnas a los headers finales (13 columnas)
        full_df.columns = [
            "",                               # blank1
            "Mes",                            # Mes_izq
            "Empresa",                        # Empresa_izq
            "Suma de Pago PF ($)",            # nueva col izquierda
            "Suma de Pago PF Def sin aj ($)", # renombrada
            "Pago de PF Def ($)",             # renombrada
            "Reliquidación ($)",              # nueva col izquierda
            "",                               # blank2
            "Mes",                            # Mes_der
            "Empresa",                        # Empresa_der
            "Paga",
            "Recibe",
            "Neto",
        ]

        output_path = folder_path.parent / output_file

        # Escribimos empezando en la fila 3 (startrow=2) para dejar 2 filas vacías
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            full_df.to_excel(
                writer,
                sheet_name="03. CUADRO DE PAGOS",
                index=False,
                header=True,
                startrow=2,   # ← deja filas 0 y 1 vacías
            )

        print(f"\nSe cargaron {len(dict_df)} dataframes desde los archivos de pagos.")
        print(f"Archivo consolidado guardado en: {output_path}")
    else:
        full_df = pd.DataFrame()
        print("\nNo se generó archivo consolidado porque no se cargaron dataframes válidos.")

    return dict_df, full_df