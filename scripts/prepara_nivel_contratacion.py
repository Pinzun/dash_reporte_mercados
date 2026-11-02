"""
prepara_nivel_contratacion.py — Inyecciones y retiros mensuales por empresa.

Insumo:  data/raw/nivel_contratacion/Nivel-de-Contratacion-AAMM[-vN].xlsx, hoja "CONTRATACIÓN"
         (coordinador.cl). Cada archivo trae TODO el historial (desde 2019).
Salida:  data/final/nivel_contratacion/nivel_contratacion_AAAA.csv
         fecha, fecha_id, empresa, tipo, accion, valor

Criterio (el mismo que aplicaba Power Query hasta 2026-11):
  - tipo:   'Físico' (columnas [kWh]) o 'Valorizado' (columnas [CLP]).
  - accion: 'Inyeccion', 'Retiro Libre', 'Retiro Regulado', 'Retiro Total'.
  - Los retiros se dejan siempre negativos (-|valor|); la inyección conserva su signo.
  - Se omiten valores vacíos. Los % de nivel de contratación no se cargan
    (se calculan en Power BI).
  - Si hay varios archivos, se usa el de AAMM más reciente (contiene a los anteriores).
"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from scripts.comun import (
    a_numero, escribir_por_anio, final_dir, listar_insumos, log_info, mes_desde_aamm,
    mover_a_procesados, raw_dir,
)

PREFIJO  = "nivel_contratacion"
COLUMNAS = ["fecha", "fecha_id", "empresa", "tipo", "accion", "valor"]
ORDEN    = ["fecha_id", "empresa", "tipo", "accion"]
HOJA     = "CONTRATACIÓN"

# columna del Excel → (tipo, accion)
COLUMNAS_VALOR = {
    "Inyeccion mensual [kWh]":       ("Físico", "Inyeccion"),
    "Retiro Libre mensual [kWh]":    ("Físico", "Retiro Libre"),
    "Retiro Regulado mensual [kWh]": ("Físico", "Retiro Regulado"),
    "Retiro Total mensual [kWh]":    ("Físico", "Retiro Total"),
    "Inyeccion mensual [CLP]":       ("Valorizado", "Inyeccion"),
    "Retiro Libre mensual [CLP]":    ("Valorizado", "Retiro Libre"),
    "Retiro Regulado mensual [CLP]": ("Valorizado", "Retiro Regulado"),
    "Retiro Total mensual [CLP]":    ("Valorizado", "Retiro Total"),
}

PATRON_NOMBRE = re.compile(r"Contratacion-(\d{4})(?:-v(\d+))?", flags=re.IGNORECASE)


def clave_archivo(ruta: Path) -> tuple[int, int, str]:
    """Orden: AAMM, luego versión, luego nombre."""
    m = PATRON_NOMBRE.search(ruta.name)
    return (int(m.group(1)), int(m.group(2) or 0), ruta.name) if m else (0, 0, ruta.name)


def leer_nivel_contratacion(ruta: Path) -> pd.DataFrame:
    df = pd.read_excel(ruta, sheet_name=HOJA, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    faltan = [c for c in ["Año-mes", "Empresa", *COLUMNAS_VALOR] if c not in df.columns]
    if faltan:
        raise ValueError(f"{ruta.name}: faltan columnas {faltan}")

    df = df[df["Año-mes"].notna() & df["Empresa"].notna()].copy()
    df["fecha"] = df["Año-mes"].astype("int64").astype(str).str.zfill(4).map(mes_desde_aamm)
    df["empresa"] = df["Empresa"].astype("str").str.strip()

    largo = df.melt(id_vars=["fecha", "empresa"], value_vars=list(COLUMNAS_VALOR),
                    var_name="columna", value_name="valor")
    largo["valor"] = a_numero(largo["valor"])
    largo = largo[largo["valor"].notna()].copy()
    largo["tipo"] = largo["columna"].map(lambda c: COLUMNAS_VALOR[c][0])
    largo["accion"] = largo["columna"].map(lambda c: COLUMNAS_VALOR[c][1])
    es_retiro = largo["accion"].str.startswith("Retiro")
    largo.loc[es_retiro, "valor"] = -largo.loc[es_retiro, "valor"].abs()

    meses = largo["fecha"]
    log_info(f"Nivel de contratación: {ruta.name} ({len(df):,} filas, "
             f"{meses.min():%Y-%m}…{meses.max():%Y-%m})")
    return largo.drop(columns="columna")


def procesar_nivel_contratacion(archivos: list[Path], carpeta_final: Path) -> list[Path]:
    if not archivos:
        return []
    ultimo = max(archivos, key=clave_archivo)
    if len(archivos) > 1:
        log_info(f"Nivel de contratación: se usa el más reciente ({ultimo.name}); "
                 f"los otros {len(archivos) - 1} quedan cubiertos por él.")
    return escribir_por_anio(leer_nivel_contratacion(ultimo), carpeta_final, PREFIJO, COLUMNAS, ORDEN)


def preparar_nivel_contratacion(base: Path | None = None, mover: bool = True) -> list[Path]:
    """Etapa del pipeline: raw/nivel_contratacion/*.xlsx → final/nivel_contratacion/."""
    archivos = listar_insumos(raw_dir("nivel_contratacion", base), ("Nivel-de-Contratacion-*.xlsx",))
    if not archivos:
        log_info("Nivel de contratación: no hay insumos nuevos en raw/nivel_contratacion.")
        return []
    procesar_nivel_contratacion(archivos, final_dir("nivel_contratacion", base))
    if mover:
        mover_a_procesados(archivos)
    return archivos
