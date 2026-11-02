"""
comun.py — Rutas, lectura/escritura de CSV y utilidades compartidas.

Convenciones de las salidas (data/final/<fuente>/<prefijo>_AAAA.csv):
  - Un archivo por año. Al procesar, solo se reemplazan los meses que llegan.
  - Columna `fecha` en formato AAAA-MM-DD y `fecha_id` entero AAAAMMDD
    (Power BI relaciona por `fecha_id`, no por fecha-hora).
  - CSV en UTF-8, separador coma, punto decimal. Se lee con
    float_precision="round_trip" para no alterar decimales al reescribir.
"""
from __future__ import annotations

import os
import re
import time
from pathlib import Path

import pandas as pd

# ── Rutas ─────────────────────────────────────────────────────────────────────
BASE_DIR        = Path(__file__).resolve().parent.parent
DATA_DIR        = BASE_DIR / "data"
RAW_DIR         = DATA_DIR / "raw"
FINAL_DIR       = DATA_DIR / "final"
DESCARGADOS_DIR = DATA_DIR / "descargados"
DICCIONARIOS_DIR = RAW_DIR / "diccionarios"
PROCESADOS      = "procesados"

FUENTES = ("cmg", "cp_potencia", "psuf", "sscc", "nivel_contratacion")


def raw_dir(fuente: str, base: Path | None = None) -> Path:
    return (base or DATA_DIR) / "raw" / fuente


def final_dir(fuente: str, base: Path | None = None) -> Path:
    return (base or DATA_DIR) / "final" / fuente


def asegurar_carpetas(base: Path | None = None) -> None:
    """Crea raw/<fuente>/procesados, final/<fuente>, descargados y diccionarios."""
    data = base or DATA_DIR
    for f in FUENTES:
        (raw_dir(f, data) / PROCESADOS).mkdir(parents=True, exist_ok=True)
        final_dir(f, data).mkdir(parents=True, exist_ok=True)
    (data / "descargados").mkdir(parents=True, exist_ok=True)
    (data / "raw" / "diccionarios").mkdir(parents=True, exist_ok=True)


# ── Log ───────────────────────────────────────────────────────────────────────
def log_info(msg: str) -> None:  print(f"[INFO]  {msg}")
def log_aviso(msg: str) -> None: print(f"[AVISO] {msg}")
def log_error(msg: str) -> None: print(f"[ERROR] {msg}")


# ── Meses ─────────────────────────────────────────────────────────────────────
MESES_ABREV = {
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
    "jul": 7, "ago": 8, "sep": 9, "oct": 10, "nov": 11, "dic": 12,
}


def mes_desde_aamm(texto: str) -> pd.Timestamp:
    """'2606' → 2026-06-01."""
    aa, mm = int(texto[:2]), int(texto[2:4])
    if not 1 <= mm <= 12:
        raise ValueError(f"Mes inválido en código AAMM '{texto}'")
    return pd.Timestamp(year=2000 + aa, month=mm, day=1)


def mes_desde_abrev(texto: str) -> pd.Timestamp:
    """'jun26' → 2026-06-01."""
    m = re.fullmatch(r"([a-z]{3})(\d{2})", texto.strip().lower())
    if not m or m.group(1) not in MESES_ABREV:
        raise ValueError(f"Código de mes no reconocido: '{texto}'")
    return pd.Timestamp(year=2000 + int(m.group(2)), month=MESES_ABREV[m.group(1)], day=1)


def fecha_id(fechas: pd.Series) -> pd.Series:
    """Fecha → entero AAAAMMDD."""
    f = pd.to_datetime(fechas)
    return (f.dt.year * 10000 + f.dt.month * 100 + f.dt.day).astype("int64")


# ── CSV ───────────────────────────────────────────────────────────────────────
def leer_csv(ruta: Path, **kwargs) -> pd.DataFrame:
    """Lee una salida propia sin alterar decimales."""
    return pd.read_csv(ruta, float_precision="round_trip", encoding="utf-8", **kwargs)


def _reemplazar_con_reintentos(origen: Path, destino: Path, intentos: int = 5) -> None:
    """os.replace con reintentos: OneDrive puede bloquear el archivo un momento (WinError 5)."""
    for i in range(intentos):
        try:
            os.replace(origen, destino)
            return
        except PermissionError:
            if i == intentos - 1:
                raise
            time.sleep(1.0 + i)


def escribir_csv(df: pd.DataFrame, ruta: Path) -> None:
    """Escribe a un temporal y luego reemplaza, para no dejar archivos a medias."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    tmp = ruta.with_name(ruta.name + ".tmp")
    df.to_csv(tmp, index=False, encoding="utf-8", lineterminator="\n")
    _reemplazar_con_reintentos(tmp, ruta)


def escribir_por_anio(
    nuevo: pd.DataFrame,
    carpeta: Path,
    prefijo: str,
    columnas: list[str],
    orden: list[str],
    prioridad: tuple[str, dict[str, int]] | None = None,
) -> list[Path]:
    """
    Mezcla `nuevo` en los archivos <carpeta>/<prefijo>_AAAA.csv.

    - `nuevo` debe tener columna `fecha` (datetime o texto AAAA-MM-DD).
    - En cada año se reemplazan solo los meses presentes en `nuevo`;
      los demás meses del archivo se conservan.
    - `prioridad=(columna, {valor: rango})`: si un mes ya existe con un rango
      mayor (ej. 'def' sobre 'pre'), se conserva lo existente y se avisa.

    Devuelve las rutas escritas.
    """
    if nuevo.empty:
        return []
    nuevo = nuevo.copy()
    nuevo["fecha"] = pd.to_datetime(nuevo["fecha"])
    nuevo["fecha_id"] = fecha_id(nuevo["fecha"])

    escritas: list[Path] = []
    for anio, df_anio in nuevo.groupby(nuevo["fecha"].dt.year):
        ruta = carpeta / f"{prefijo}_{anio}.csv"
        meses_nuevos = set(df_anio["fecha_id"] // 100)

        if ruta.exists():
            existente = leer_csv(ruta)
            existente["fecha"] = pd.to_datetime(existente["fecha"], format="%Y-%m-%d")
            mes_ex = existente["fecha_id"] // 100

            if prioridad:
                col, rango = prioridad
                r_ex = existente.groupby(mes_ex)[col].agg(lambda s: max(rango.get(v, -1) for v in s))
                mes_nu = df_anio["fecha_id"] // 100
                r_nu = df_anio.groupby(mes_nu)[col].agg(lambda s: max(rango.get(v, -1) for v in s))
                conservar = sorted(m for m in meses_nuevos if m in r_ex.index and r_ex[m] > r_nu[m])
                if conservar:
                    log_aviso(f"{ruta.name}: se conservan los meses {conservar} "
                              f"(ya tienen '{col}' de mayor prioridad que lo recibido).")
                    df_anio = df_anio[~mes_nu.isin(conservar)]
                    meses_nuevos -= set(conservar)

            existente = existente[~mes_ex.isin(meses_nuevos)]
            df_anio = pd.concat([existente, df_anio], ignore_index=True)

        df_anio = df_anio.sort_values(orden, kind="stable")
        df_anio = df_anio.assign(fecha=df_anio["fecha"].dt.strftime("%Y-%m-%d"))
        escribir_csv(df_anio[columnas], ruta)
        escritas.append(ruta)
        log_info(f"Escrito {ruta.relative_to(ruta.parents[2])} "
                 f"({len(df_anio):,} filas; meses actualizados: {len(meses_nuevos)})")
    return escritas


# ── Insumos ───────────────────────────────────────────────────────────────────
def listar_insumos(carpeta: Path, patrones: tuple[str, ...]) -> list[Path]:
    """Archivos del nivel superior de `carpeta` (no subcarpetas), sin temporales de Excel."""
    if not carpeta.exists():
        return []
    archivos = {p for pat in patrones for p in carpeta.glob(pat)
                if p.is_file() and not p.name.startswith("~$")}
    return sorted(archivos)


def mover_a_procesados(archivos: list[Path]) -> None:
    """Mueve insumos ya cargados a <carpeta>/procesados/ (reemplaza si ya existe)."""
    for p in archivos:
        destino = p.parent / PROCESADOS / p.name
        destino.parent.mkdir(parents=True, exist_ok=True)
        _reemplazar_con_reintentos(p, destino)
        log_info(f"Movido a {PROCESADOS}/: {p.name}")


def a_numero(serie: pd.Series) -> pd.Series:
    """Convierte a número; textos no numéricos quedan NaN."""
    return pd.to_numeric(serie, errors="coerce")
