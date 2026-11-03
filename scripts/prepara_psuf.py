"""
prepara_psuf.py — Potencia de suficiencia por central (informe anual del CEN).

Insumo:  data/raw/psuf/InformeSUFAA_{DEF|PRO}[_AAMM][_vN…].xlsx, hoja "Resumen"
         (coordinador.cl → Mercados → Potencia de suficiencia; descarga manual).
         AA es el año del informe.
Diccionario: data/raw/diccionarios/Homologación potencia.xlsx (Tec1 → Tecnología)
Salida:  data/final/psuf/psuf_AAAA.csv
         anio, central, empresa, tecnologia, tecnologia_grupo, subsistema, psuf_mw, estado, archivo

Criterio (el mismo que aplicaba Power Query hasta 2026-11):
  - Un informe por año: DEF gana a PRO; entre PRO, el de AAMM más reciente;
    luego la versión más alta. El año se reemplaza completo.
  - Columna PSUF; si no existe, PSUF DEF (los PRO recientes traen PSUF PRE y PSUF DEF).
  - Se omiten filas sin PSUF numérico.
  - tecnologia_grupo: homologación de TECNOLOGÍA (vacío si no está en el diccionario).
"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from scripts.comun import (
    DICCIONARIOS_DIR, a_numero, escribir_csv, final_dir, leer_csv, listar_insumos,
    log_aviso, log_info, mover_a_procesados, raw_dir,
)

PREFIJO  = "psuf"
COLUMNAS = ["anio", "central", "empresa", "tecnologia", "tecnologia_grupo",
            "subsistema", "psuf_mw", "estado", "archivo"]
HOJA     = "Resumen"
ARCHIVO_HOMOLOGACION = "Homologación potencia.xlsx"
# Los informes PRO recientes del CEN traen "PSUF PRE" y "PSUF DEF"; el dashboard usa
# PSUF DEF (verificado 2026-11: InformeSUF26_PRO_2606 coincide fila a fila, 11.872,8 MW).
COLUMNAS_PSUF = ("PSUF", "PSUF DEF")

PATRON_NOMBRE = re.compile(
    r"InformeSUF(\d{2})_(DEF|PRO)(?:_(\d{4}))?(?:[_ ]v(\d+)(?:[._](\d+))?)?", flags=re.IGNORECASE)


def clave_informe(ruta: Path) -> tuple[int, tuple]:
    """(año, prioridad) — mayor prioridad = informe que se usa para ese año."""
    m = PATRON_NOMBRE.search(ruta.name)
    if not m:
        raise ValueError(f"{ruta.name}: el nombre no sigue el formato InformeSUFAA_DEF/PRO…")
    anio = 2000 + int(m.group(1))
    es_def = m.group(2).upper() == "DEF"
    return anio, (int(es_def), int(m.group(3) or 0), int(m.group(4) or 0), int(m.group(5) or 0))


def leer_homologacion(carpeta: Path = DICCIONARIOS_DIR) -> dict[str, str]:
    ruta = carpeta / ARCHIVO_HOMOLOGACION
    if not ruta.exists():
        log_aviso(f"No existe {ruta}; tecnologia_grupo quedará vacía.")
        return {}
    df = pd.read_excel(ruta, engine="openpyxl")
    return {str(k).strip(): str(v).strip() for k, v in zip(df["Tec1"], df["Tecnología"]) if pd.notna(k)}


def leer_informe(ruta: Path, homologacion: dict[str, str]) -> pd.DataFrame:
    anio, (es_def, *_ ) = clave_informe(ruta)
    df = pd.read_excel(ruta, sheet_name=HOJA, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    col_psuf = next((c for c in COLUMNAS_PSUF if c in df.columns), None)
    faltan = [c for c in ("CENTRAL", "EMPRESA", "TECNOLOGÍA", "SUBSISTEMA") if c not in df.columns]
    if col_psuf is None:
        faltan.append(" o ".join(COLUMNAS_PSUF))
    if faltan:
        raise ValueError(f"{ruta.name}: faltan columnas {faltan} en la hoja '{HOJA}'")

    out = pd.DataFrame({
        "anio": anio,
        "central": df["CENTRAL"].astype("str").str.strip(),
        "empresa": df["EMPRESA"].astype("str").str.strip(),
        "tecnologia": df["TECNOLOGÍA"].astype("str").str.strip(),
        "subsistema": a_numero(df["SUBSISTEMA"]).astype("Int64"),
        "psuf_mw": a_numero(df[col_psuf]),
    })
    out = out[out["psuf_mw"].notna()].copy()
    out["tecnologia_grupo"] = out["tecnologia"].map(homologacion)
    sin_grupo = sorted(out.loc[out["tecnologia_grupo"].isna(), "tecnologia"].unique())
    if sin_grupo and homologacion:
        log_aviso(f"{ruta.name}: tecnologías sin homologar {sin_grupo}. "
                  f"Agrégalas a raw/diccionarios/{ARCHIVO_HOMOLOGACION}.")
    out["estado"] = "def" if es_def else "pre"
    out["archivo"] = ruta.name
    log_info(f"Suficiencia: {ruta.name} ({anio}, {len(out):,} centrales, {out['psuf_mw'].sum():,.1f} MW)")
    return out[COLUMNAS]


def procesar_psuf(archivos: list[Path], carpeta_final: Path,
                  carpeta_diccionarios: Path = DICCIONARIOS_DIR) -> list[Path]:
    if not archivos:
        return []
    homologacion = leer_homologacion(carpeta_diccionarios)
    elegidos: dict[int, Path] = {}
    for a in archivos:
        anio, prio = clave_informe(a)
        if anio not in elegidos or prio > clave_informe(elegidos[anio])[1]:
            elegidos[anio] = a

    escritas = []
    for anio, ruta in sorted(elegidos.items()):
        destino = carpeta_final / f"{PREFIJO}_{anio}.csv"
        if destino.exists():
            actual = leer_csv(destino, usecols=["estado", "archivo"])
            if (actual["estado"] == "def").any() and clave_informe(ruta)[1][0] == 0:
                log_aviso(f"Suficiencia {anio}: ya hay informe DEF ({actual['archivo'].iloc[0]}); "
                          f"se ignora {ruta.name}.")
                continue
        escribir_csv(leer_informe(ruta, homologacion), destino)
        log_info(f"Escrito final/psuf/{destino.name}")
        escritas.append(destino)
    return escritas


def preparar_psuf(base: Path | None = None, mover: bool = True) -> list[Path]:
    """Etapa del pipeline: raw/psuf/InformeSUF*.xlsx → final/psuf/."""
    archivos = listar_insumos(raw_dir("psuf", base), ("InformeSUF*.xlsx",))
    if not archivos:
        log_info("Suficiencia: no hay informes nuevos en raw/psuf.")
        return []
    dicc = (base / "raw" / "diccionarios") if base else DICCIONARIOS_DIR
    procesar_psuf(archivos, final_dir("psuf", base), dicc)
    if mover:
        mover_a_procesados(archivos)
    return archivos
