"""
prepara_sscc.py — Cuadro de pagos de Servicios Complementarios (recurso técnico).

Insumo:  data/raw/sscc/1_CUADROS_PAGO_SSCC_AAMM_{def|pre}.xlsm, hoja "01.SSCC_Recurso_Técnico"
Salida:  data/final/sscc/sscc_AAAA.csv
         fecha, fecha_id, empresa, concepto, procedimiento, valor_clp, estado

Criterio (el mismo que aplicaba Power Query hasta 2026-11):
  - Filas con valor en la columna E (PAGA), excluido el encabezado.
  - B = Concepto, C = Empresa, D = RECIBE, E = PAGA, F = SEN (Balance).
  - Paga se deja siempre negativa: Paga = -|PAGA|.
  - Formato largo: procedimiento ∈ {Paga, Recibe, Balance}; se omiten valores vacíos.
  - Mes desde el nombre del archivo (AAMM); se compara con la celda D1.
  - estado: 'pre' si el nombre dice _pre; si no 'def' (_def, _Definitivo, _R01D).
    Un mes 'def' no se reemplaza con 'pre'.
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
import pandas as pd

from scripts.comun import (
    a_numero, escribir_por_anio, final_dir, listar_insumos, log_aviso, log_info,
    mes_desde_aamm, mover_a_procesados, raw_dir,
)

PREFIJO   = "sscc"
COLUMNAS  = ["fecha", "fecha_id", "empresa", "concepto", "procedimiento", "valor_clp", "estado"]
ORDEN     = ["fecha_id", "empresa", "concepto", "procedimiento"]
PRIORIDAD = ("estado", {"pre": 0, "def": 1})
HOJA      = "01.SSCC_Recurso_Técnico"
PROCEDIMIENTOS = ("Paga", "Recibe", "Balance")

PATRON_NOMBRE = re.compile(r"SSCC_(\d{4})(?:_|\.|$)", flags=re.IGNORECASE)


def estado_desde_nombre(nombre: str) -> str:
    """'pre' si el nombre dice _pre; si no 'def' (_def, _Definitivo, _R01D = recálculo definitivo…)."""
    return "pre" if re.search(r"_pre(?:liminar)?(?:[_.]|$)", nombre, flags=re.IGNORECASE) else "def"


def leer_sscc(ruta: Path) -> pd.DataFrame:
    m = PATRON_NOMBRE.search(ruta.name)
    if not m:
        raise ValueError(f"{ruta.name}: el nombre no sigue el formato 1_CUADROS_PAGO_SSCC_AAMM_….xlsm")
    fecha = mes_desde_aamm(m.group(1))
    estado = estado_desde_nombre(ruta.name)

    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        if HOJA not in wb.sheetnames:
            raise ValueError(f"{ruta.name}: no tiene la hoja '{HOJA}'.")
        filas = list(wb[HOJA].iter_rows(min_col=1, max_col=6, values_only=True))
    finally:
        wb.close()

    mes_hoja = filas[0][3] if filas and len(filas[0]) > 3 else None
    if hasattr(mes_hoja, "year") and (mes_hoja.year, mes_hoja.month) != (fecha.year, fecha.month):
        log_aviso(f"{ruta.name}: la celda D1 dice {mes_hoja:%Y-%m}; se usa el mes del nombre ({fecha:%Y-%m}).")

    registros = []
    for fila in filas:
        fila = tuple(fila) + (None,) * (6 - len(fila))
        _, concepto, empresa, recibe, paga, balance = fila
        if paga is None or (isinstance(paga, str) and paga.strip().upper() == "PAGA"):
            continue
        registros.append((concepto, empresa, recibe, paga, balance))

    df = pd.DataFrame(registros, columns=["concepto", "empresa", "Recibe", "Paga", "Balance"])
    for c in PROCEDIMIENTOS:
        df[c] = a_numero(df[c])
    df["Paga"] = -df["Paga"].abs()
    for c in ("concepto", "empresa"):
        df[c] = df[c].astype("str").str.strip().where(df[c].notna())

    largo = df.melt(id_vars=["concepto", "empresa"], value_vars=list(PROCEDIMIENTOS),
                    var_name="procedimiento", value_name="valor_clp")
    largo = largo[largo["valor_clp"].notna()].copy()
    largo["fecha"] = fecha
    largo["estado"] = estado
    log_info(f"SSCC: {ruta.name} ({len(df):,} filas, {fecha:%Y-%m}, {estado})")
    return largo


def procesar_sscc(archivos: list[Path], carpeta_final: Path) -> list[Path]:
    if not archivos:
        return []
    partes = [leer_sscc(r) for r in archivos]
    datos = pd.concat(partes, ignore_index=True)
    # Si llegan 'pre' y 'def' del mismo mes en la misma corrida, queda 'def'.
    mes = datos["fecha"].dt.year * 100 + datos["fecha"].dt.month
    rango = datos["estado"].map(PRIORIDAD[1])
    datos = datos[rango == rango.groupby(mes).transform("max")]
    return escribir_por_anio(datos, carpeta_final, PREFIJO, COLUMNAS, ORDEN, prioridad=PRIORIDAD)


def preparar_sscc(base: Path | None = None, mover: bool = True) -> list[Path]:
    """Etapa del pipeline: raw/sscc/*.xlsm → final/sscc/."""
    archivos = listar_insumos(raw_dir("sscc", base), ("1_CUADROS_PAGO_SSCC_*.xlsm",))
    if not archivos:
        log_info("SSCC: no hay insumos nuevos en raw/sscc.")
        return []
    procesar_sscc(archivos, final_dir("sscc", base))
    if mover:
        mover_a_procesados(archivos)
    return archivos
