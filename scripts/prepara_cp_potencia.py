"""
prepara_cp_potencia.py — Cuadros de pago de potencia de suficiencia por empresa.

Insumos (data/raw/cp_potencia/):
  - Mensual (CEN, ZIP Balance_Psuf → 06. Cuadro de pago):
      BPre Cuadro de Pago_mmmAA_*.xlsm, hoja "01. CUADRO DE PAGOS ..."
  - Anual de reliquidación (CEN): CP_Potencia_AA_def.xlsm, hoja "03. CUADRO DE PAGOS"
  El tipo se reconoce por las hojas del libro, no por el nombre del archivo.

Salida: data/final/cp_potencia/cp_potencia_AAAA.csv
  fecha, fecha_id, empresa, pago_pf_pre, pago_pf_def, reliquidacion, estado, archivo

Criterio (acordado 2026-11-02):
  - pago_pf_pre  = pago del balance mensual.
      · Mensual: columna "Pago de PF Def ($)" (pese al nombre, es el pago mensual).
      · Anual:   columna "Suma de Pago PF ($)".
  - pago_pf_def  = valor reliquidado ("Pago de PF Def ($)" del anual). Vacío si es mensual.
  - reliquidacion = "Reliquidación ($)" del anual. Vacío si es mensual.
  - estado = 'def' (anual) o 'pre' (mensual). Un mes 'def' no se reemplaza con 'pre'.
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
import pandas as pd

from scripts.comun import (
    a_numero, escribir_por_anio, final_dir, listar_insumos, log_aviso, log_info,
    mes_desde_abrev, mover_a_procesados, raw_dir,
)

PREFIJO   = "cp_potencia"
COLUMNAS  = ["fecha", "fecha_id", "empresa", "pago_pf_pre", "pago_pf_def",
             "reliquidacion", "estado", "archivo"]
ORDEN     = ["fecha_id", "empresa"]
PRIORIDAD = ("estado", {"pre": 0, "def": 1})

HOJA_MENSUAL = "01. CUADRO DE PAGOS"   # prefijo
HOJA_ANUAL   = "03. CUADRO DE PAGOS"   # nombre exacto


def tipo_libro(nombres_hojas: list[str]) -> str | None:
    if any(h.startswith(HOJA_MENSUAL) for h in nombres_hojas):
        return "mensual"
    if HOJA_ANUAL in nombres_hojas:
        return "anual"
    return None


def _indices(encabezado: tuple, nombres: dict[str, str]) -> dict[str, int]:
    """Posición (primera aparición) de cada encabezado buscado."""
    limpio = [str(v).strip() if v is not None else "" for v in encabezado]
    idx = {}
    for clave, nombre in nombres.items():
        if nombre not in limpio:
            raise ValueError(f"No se encontró la columna '{nombre}' en el encabezado {limpio}")
        idx[clave] = limpio.index(nombre)
    return idx


def _filas_tabla(ws, nombres: dict[str, str], max_busqueda: int = 15):
    """Encuentra la fila de encabezado (la que contiene 'Empresa') y entrega (índices, filas siguientes)."""
    filas = ws.iter_rows(values_only=True)
    previas = []
    for _ in range(max_busqueda):
        fila = next(filas, None)
        if fila is None:
            break
        previas.append(fila)
        if any(isinstance(v, str) and v.strip() == "Empresa" for v in fila):
            return previas, _indices(fila, nombres), filas
    raise ValueError(f"No se encontró la fila de encabezado en la hoja '{ws.title}'")


def leer_cuadro_mensual(ruta: Path, wb) -> pd.DataFrame:
    hoja = next(h for h in wb.sheetnames if h.startswith(HOJA_MENSUAL))
    previas, idx, filas = _filas_tabla(wb[hoja], {"empresa": "Empresa", "pago": "Pago de PF Def ($)"})

    # Mes: celda junto a "Mes" en la primera fila; si no, desde el nombre (…_jun26_…)
    fecha = None
    for v_prev, v in zip(previas[0], previas[0][1:]):
        if isinstance(v_prev, str) and v_prev.strip() == "Mes" and hasattr(v, "year"):
            fecha = pd.Timestamp(v.year, v.month, 1)
    m = re.search(r"Pago_([a-z]{3}\d{2})", ruta.name, flags=re.IGNORECASE)
    fecha_nombre = mes_desde_abrev(m.group(1)) if m else None
    if fecha is None:
        fecha = fecha_nombre
    elif fecha_nombre is not None and fecha_nombre != fecha:
        log_aviso(f"{ruta.name}: el mes del nombre ({fecha_nombre:%Y-%m}) no coincide "
                  f"con el de la hoja ({fecha:%Y-%m}). Se usa el de la hoja.")
    if fecha is None:
        raise ValueError(f"{ruta.name}: no se pudo determinar el mes.")

    registros = [(fila[idx["empresa"]], fila[idx["pago"]]) for fila in filas
                 if len(fila) > idx["pago"] and isinstance(fila[idx["empresa"]], str)
                 and fila[idx["empresa"]].strip()]
    df = pd.DataFrame(registros, columns=["empresa", "pago_pf_pre"])
    df["fecha"] = fecha
    df["pago_pf_def"] = float("nan")
    df["reliquidacion"] = float("nan")
    df["estado"] = "pre"
    return df


def leer_cuadro_anual(ruta: Path, wb) -> pd.DataFrame:
    _, idx, filas = _filas_tabla(wb[HOJA_ANUAL], {
        "mes": "Mes", "empresa": "Empresa", "pre": "Suma de Pago PF ($)",
        "def": "Pago de PF Def ($)", "reliq": "Reliquidación ($)",
    })
    registros = []
    for fila in filas:
        if len(fila) <= idx["reliq"]:
            continue
        mes, empresa = fila[idx["mes"]], fila[idx["empresa"]]
        if not hasattr(mes, "year") or not isinstance(empresa, str) or not empresa.strip():
            continue
        registros.append((pd.Timestamp(mes.year, mes.month, 1), empresa,
                          fila[idx["pre"]], fila[idx["def"]], fila[idx["reliq"]]))
    df = pd.DataFrame(registros, columns=["fecha", "empresa", "pago_pf_pre", "pago_pf_def", "reliquidacion"])
    df["estado"] = "def"
    return df


def leer_cuadro(ruta: Path) -> pd.DataFrame:
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        tipo = tipo_libro(wb.sheetnames)
        if tipo == "mensual":
            df = leer_cuadro_mensual(ruta, wb)
        elif tipo == "anual":
            df = leer_cuadro_anual(ruta, wb)
        else:
            raise ValueError(f"{ruta.name}: no tiene hoja '{HOJA_MENSUAL}…' ni '{HOJA_ANUAL}'.")
    finally:
        wb.close()
    df["empresa"] = df["empresa"].str.strip()
    for c in ("pago_pf_pre", "pago_pf_def", "reliquidacion"):
        df[c] = a_numero(df[c])
    df["archivo"] = ruta.name
    meses = sorted(df["fecha"].dt.strftime("%Y-%m").unique())
    log_info(f"Potencia: {ruta.name} ({tipo}, {len(df):,} filas, meses {meses[0]}…{meses[-1]})")
    return df


def _prioridad_archivo(nombre: str) -> int:
    """Entre mensuales del mismo mes, el del ZIP definitivo (_def) gana al preliminar."""
    return 1 if re.search(r"_def\b|_def\.", nombre, flags=re.IGNORECASE) else 0


def procesar_cp_potencia(archivos: list[Path], carpeta_final: Path) -> list[Path]:
    if not archivos:
        return []
    datos = pd.concat([leer_cuadro(r) for r in archivos], ignore_index=True)

    # Dentro de esta corrida: por mes, gana 'def' (anual); entre mensuales, el _def; luego el último.
    datos["_rango"] = datos["estado"].map(PRIORIDAD[1]) * 10 + datos["archivo"].map(_prioridad_archivo)
    mes = datos["fecha"].dt.year * 100 + datos["fecha"].dt.month
    mejor = datos.groupby(mes)["_rango"].transform("max")
    datos = datos[datos["_rango"] == mejor]
    mes = datos["fecha"].dt.year * 100 + datos["fecha"].dt.month
    archivo_mes = datos.groupby(mes)["archivo"].transform("last")
    datos = datos[datos["archivo"] == archivo_mes].drop(columns="_rango")

    return escribir_por_anio(datos, carpeta_final, PREFIJO, COLUMNAS, ORDEN, prioridad=PRIORIDAD)


def preparar_cp_potencia(base: Path | None = None, mover: bool = True) -> list[Path]:
    """Etapa del pipeline: raw/cp_potencia/*.xlsm → final/cp_potencia/."""
    archivos = listar_insumos(raw_dir("cp_potencia", base), ("*.xlsm", "*.xlsx"))
    validos = []
    for a in archivos:
        if a.suffix.lower() == ".xlsx" and not a.name.upper().startswith("CP_POTENCIA"):
            continue  # p. ej. PSuficiencia_Pre*.xlsx: no es un cuadro de pago
        validos.append(a)
    if not validos:
        log_info("Potencia: no hay cuadros de pago nuevos en raw/cp_potencia.")
        return []
    procesar_cp_potencia(validos, final_dir("cp_potencia", base))
    if mover:
        mover_a_procesados(validos)
    return validos
