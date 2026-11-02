"""
prepara_cmg.py — Costo marginal real horario por barra.

Insumo:  data/raw/cmg/cmgAAMM_15min_formateado.csv  (CEN, 03 Bases de Datos)
Salida:  data/final/cmg/cmg_horario_AAAA.csv
         fecha, fecha_id, hora, barra, cmg_usd_mwh

Criterio: promedio simple de los 4 cuartos de hora de cada hora y barra
(igual que el antiguo cmg_promedio_horario.py).

Formatos de insumo reconocidos (el CEN los cambió en el tiempo):
  - 2408–2411: FECHA;HORA;MINUTO;BARRA;CMg[mills/kWh];...   (mills/kWh = USD/MWh)
  - 2412–2507: ...;BARRA;...;CMg[USD/MWh];...
  - 2508–    : nombre_barra;tension;FECHA;HORA;MINUTO;...;CMg[USD/MWh];...;nombre_barra_cmg;USD
  - Históricos ya promediados (*_promedio.csv): FECHA,HORA,BARRA,CMg[USD/MWh] o CMgR[USD/MWh]
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from scripts.comun import (
    a_numero, escribir_por_anio, final_dir, listar_insumos, log_aviso, log_info,
    mover_a_procesados, raw_dir,
)

PREFIJO  = "cmg_horario"
COLUMNAS = ["fecha", "fecha_id", "hora", "barra", "cmg_usd_mwh"]
ORDEN    = ["fecha_id", "hora", "barra"]

# Nombre de la columna de CMg según la época (todas en USD/MWh)
COLUMNAS_CMG   = ("CMg[USD/MWh]", "CMgR[USD/MWh]", "CMg[mills/kWh]")
COLUMNAS_BARRA = ("nombre_barra_cmg", "BARRA")


def leer_cmg(ruta: Path) -> pd.DataFrame:
    """Lee un CSV de CMg (15 minutos u horario) y devuelve el promedio horario por barra."""
    with open(ruta, encoding="latin-1") as fh:
        cabecera = fh.readline().strip()
    sep = ";" if ";" in cabecera else ","
    columnas = [c.strip() for c in cabecera.split(sep)]

    col_barra = next((c for c in COLUMNAS_BARRA if c in columnas), None)
    col_cmg   = next((c for c in COLUMNAS_CMG if c in columnas), None)
    faltan = [n for n, c in (("barra", col_barra), ("CMg", col_cmg)) if c is None]
    faltan += [c for c in ("FECHA", "HORA") if c not in columnas]
    if faltan:
        raise ValueError(f"{ruta.name}: faltan columnas {faltan}. Encabezado: {columnas}")

    df = pd.read_csv(
        ruta, sep=sep, encoding="latin-1", usecols=["FECHA", "HORA", col_barra, col_cmg],
        dtype={col_barra: "str"}, float_precision="round_trip",
    ).rename(columns={"FECHA": "fecha_txt", "HORA": "hora", col_barra: "barra", col_cmg: "cmg_usd_mwh"})

    df["barra"] = df["barra"].str.strip()
    df["cmg_usd_mwh"] = a_numero(df["cmg_usd_mwh"])
    nulos = int(df["cmg_usd_mwh"].isna().sum())
    if nulos:
        log_aviso(f"{ruta.name}: {nulos:,} valores de CMg no numéricos o vacíos (se ignoran en el promedio).")

    horario = df.groupby(["fecha_txt", "hora", "barra"], as_index=False)["cmg_usd_mwh"].mean()
    horario["fecha"] = pd.to_datetime(horario["fecha_txt"].astype("int64").astype(str), format="%Y%m%d")
    horario["hora"] = horario["hora"].astype("int64")
    return horario.drop(columns="fecha_txt")


def procesar_cmg(archivos: list[Path], carpeta_final: Path) -> list[Path]:
    """Lee los insumos, agrupa por año y mezcla por mes en las salidas anuales."""
    por_anio: dict[int, list[pd.DataFrame]] = {}
    for ruta in archivos:
        log_info(f"CMg: leyendo {ruta.name}")
        df = leer_cmg(ruta)
        meses = sorted((df["fecha"].dt.year * 100 + df["fecha"].dt.month).unique())
        if len(meses) > 1:
            log_aviso(f"{ruta.name}: trae datos de varios meses {meses}.")
        for anio, sub in df.groupby(df["fecha"].dt.year):
            por_anio.setdefault(int(anio), []).append(sub)

    escritas: list[Path] = []
    for anio in sorted(por_anio):
        datos = pd.concat(por_anio[anio], ignore_index=True)
        # Si dos insumos traen el mismo mes, gana el último leído (orden alfabético).
        datos = datos.drop_duplicates(subset=["fecha", "hora", "barra"], keep="last")
        escritas += escribir_por_anio(datos, carpeta_final, PREFIJO, COLUMNAS, ORDEN)
    return escritas


def preparar_cmg(base: Path | None = None, mover: bool = True) -> list[Path]:
    """Etapa del pipeline: raw/cmg/*.csv → final/cmg/. Devuelve los insumos procesados."""
    archivos = listar_insumos(raw_dir("cmg", base), ("*.csv",))
    if not archivos:
        log_info("CMg: no hay insumos nuevos en raw/cmg.")
        return []
    procesar_cmg(archivos, final_dir("cmg", base))
    if mover:
        mover_a_procesados(archivos)
    return archivos
