"""
carga_historica.py — Construye data/final/ desde los archivos que usaba Power BI
hasta 2026-11 (data/processed/). Se corre UNA vez, al migrar al nuevo pipeline.

No mueve ni modifica nada en data/processed/ ni en data/raw/: solo lee.

  CMg            processed/Costos marginales/Post procesa/*_promedio.csv  (ya horarios)
  Potencia       processed/Cuadros de pago potencia/CP_Potencia_AA_def.xlsm (anuales)
                 + raw/cp_potencia/BPre Cuadro de Pago_*.xlsm (mensuales del año en curso)
  Suficiencia    processed/Potencia de suficiencia/InformeSUF*.xlsx
  SSCC           processed/Cuadros de pago SSCC/*.xlsm + raw/sscc/*.xlsm
  Nivel contr.   processed/Nivel de contratacion/Nivel-de-Contratacion-*.xlsx
  Diccionario    processed/Homologación potencia.xlsx → raw/diccionarios/ (copia, si falta)

Uso (desde la carpeta del proyecto):
  python -m scripts.carga_historica
  python -m scripts.carga_historica --solo cmg sscc     # algunas fuentes
"""
from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path

from scripts.comun import (
    DATA_DIR, DICCIONARIOS_DIR, asegurar_carpetas, final_dir, listar_insumos, log_aviso,
    log_info, raw_dir,
)
from scripts.prepara_cmg import procesar_cmg
from scripts.prepara_cp_potencia import procesar_cp_potencia
from scripts.prepara_nivel_contratacion import procesar_nivel_contratacion
from scripts.prepara_psuf import ARCHIVO_HOMOLOGACION, procesar_psuf
from scripts.prepara_sscc import procesar_sscc

PROCESSED = DATA_DIR / "processed"


def _cmg() -> None:
    archivos = listar_insumos(PROCESSED / "Costos marginales" / "Post procesa", ("*.csv",))
    procesar_cmg(archivos, final_dir("cmg"))


def _cp_potencia() -> None:
    anuales = listar_insumos(PROCESSED / "Cuadros de pago potencia", ("CP_Potencia_*_def.xlsm",))
    mensuales = listar_insumos(raw_dir("cp_potencia"), ("BPre Cuadro de Pago_*.xlsm",))
    procesar_cp_potencia(anuales + mensuales, final_dir("cp_potencia"))


def _psuf() -> None:
    destino = DICCIONARIOS_DIR / ARCHIVO_HOMOLOGACION
    origen = PROCESSED / ARCHIVO_HOMOLOGACION
    if not destino.exists() and origen.exists():
        shutil.copy2(origen, destino)
        log_info(f"Copiado {ARCHIVO_HOMOLOGACION} a raw/diccionarios/")
    archivos = listar_insumos(PROCESSED / "Potencia de suficiencia", ("InformeSUF*.xlsx",))
    procesar_psuf(archivos, final_dir("psuf"))


def _sscc() -> None:
    archivos = (listar_insumos(PROCESSED / "Cuadros de pago SSCC", ("1_CUADROS_PAGO_SSCC_*.xlsm",))
                + listar_insumos(raw_dir("sscc"), ("1_CUADROS_PAGO_SSCC_*.xlsm",)))
    procesar_sscc(archivos, final_dir("sscc"))


def _nivel_contratacion() -> None:
    archivos = listar_insumos(PROCESSED / "Nivel de contratacion", ("Nivel-de-Contratacion-*.xlsx",))
    procesar_nivel_contratacion(archivos, final_dir("nivel_contratacion"))


CARGAS = {
    "cmg": _cmg,
    "cp_potencia": _cp_potencia,
    "psuf": _psuf,
    "sscc": _sscc,
    "nivel_contratacion": _nivel_contratacion,
}


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Carga histórica a data/final (una vez)")
    p.add_argument("--solo", nargs="+", choices=list(CARGAS), help="Fuentes a cargar (default: todas)")
    args = p.parse_args(argv)

    if not PROCESSED.exists():
        log_aviso(f"No existe {PROCESSED}; nada que cargar.")
        return 1
    asegurar_carpetas()
    for nombre in args.solo or CARGAS:
        print(f"\n=== Carga histórica: {nombre} ===")
        CARGAS[nombre]()
    print("\n[FIN] Carga histórica terminada. data/processed/ no se modificó.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
