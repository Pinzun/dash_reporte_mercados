#!/usr/bin/env python3
"""
main.py — Pipeline completo del Dashboard de Mercados Eléctricos
=================================================================
Etapas:
  1. Descarga   → data/descargados/
  2. Extracción → data/raw/
  3. Proceso    → data/processed/

Uso:
  python main.py --anio 2026 --mes 6
  python main.py --anio 2026 --mes 6 --solo-procesar   # salta descarga y extracción
  python main.py --anio 2026 --mes 6 --solo-descargar  # solo descarga y extracción
"""
from __future__ import annotations

import argparse
import sys
from calendar import monthrange
from datetime import date
from pathlib import Path
import msal
import requests as req
from config import TENANT_ID, CLIENT_ID, CLIENT_SECRET, WORKSPACE_ID, DATASET_ID

# ── Rutas base ────────────────────────────────────────────────────────────────
BASE_DIR          = Path(__file__).parent
DESCARGADOS_DIR   = BASE_DIR / "data" / "descargados"
RAW_DIR           = BASE_DIR / "data" / "raw"
PROCESSED_DIR     = BASE_DIR / "data" / "processed"

# Subcarpetas de descarga
DESC_CP_POTENCIA  = DESCARGADOS_DIR / "cp_potencia"
DESC_SSCC         = DESCARGADOS_DIR / "sscc"
DESC_CMG          = DESCARGADOS_DIR / "cmg"
DESC_NC           = DESCARGADOS_DIR / "nivel_contratacion"

# Subcarpetas raw (input de scripts de proceso)
RAW_CP_POTENCIA   = RAW_DIR / "cp_potencia"
RAW_CMG           = RAW_DIR / "cmg"

# Subcarpetas de resultados
PROC_POTENCIA     = PROCESSED_DIR / "Cuadros de pago potencia"
PROC_CMG          = PROCESSED_DIR / "Costos marginales" / "Post procesa"

# ── Imports de scripts propios ────────────────────────────────────────────────
from scripts.scraper.descargador import (
    descargar_lote_plabacom,
    descargar_suficiencia_potencia,
    descargar_sscc,
    descargar_nivel_contratacion,
    descargar_cmg_rango,
)
from scripts.scraper.extractor import extraer_todos
from scripts.crea_cp_potencia import crea_cp_potencia
from scripts.cmg_promedio_horario import calcula_cmg_promedio_horario


# ── Helpers ───────────────────────────────────────────────────────────────────

def _crear_carpetas() -> None:
    """Crea todas las carpetas necesarias si no existen."""
    for carpeta in [
        DESC_CP_POTENCIA, DESC_SSCC, DESC_CMG, DESC_NC,
        RAW_CP_POTENCIA, RAW_CMG,
        PROC_POTENCIA, PROC_CMG,
    ]:
        carpeta.mkdir(parents=True, exist_ok=True)


def _log(msg: str) -> None:
    print(f"\n{'='*60}\n  {msg}\n{'='*60}")


# ── Etapas del pipeline ───────────────────────────────────────────────────────

def etapa_actualizar_dashboard() -> None:
    _log("ETAPA 4 — REFRESH POWER BI SERVICE")

    app = msal.ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET,
    )
    token = app.acquire_token_for_client(
        scopes=["https://analysis.windows.net/powerbi/api/.default"]
    )

    if "access_token" not in token:
        print(f"✗ Error al obtener token: {token.get('error_description')}")
        return

    url = (f"https://api.powerbi.com/v1.0/myorg/groups/"
           f"{WORKSPACE_ID}/datasets/{DATASET_ID}/refreshes")
    r = req.post(
        url,
        headers={"Authorization": f"Bearer {token['access_token']}"},
        json={"notifyOption": "NoNotification"},
    )

    if r.status_code == 202:
        print("✓ Refresh disparado correctamente en Power BI Service.")
    else:
        print(f"✗ Error {r.status_code}: {r.text}")

def etapa_descarga(anio: int, mes: int) -> None:
    _log(f"ETAPA 1 — DESCARGA ({anio}-{mes:02d})")

    # Transferencias económicas (cuadros de pago energía)
    descargar_lote_plabacom(anio, mes, carpeta=DESC_CP_POTENCIA)

    # Suficiencia de potencia
    descargar_suficiencia_potencia(anio, mes, carpeta=DESC_CP_POTENCIA)

    # Balance SSCC
    descargar_sscc(anio, mes, carpeta=DESC_SSCC)

    # Nivel de contratación
    descargar_nivel_contratacion(anio, mes, carpeta=DESC_NC)

    # CMG diario — rango completo del mes
    inicio = date(anio, mes, 1)
    fin    = date(anio, mes, monthrange(anio, mes)[1])
    descargar_cmg_rango(inicio, fin, carpeta=DESC_CMG)


def etapa_extraccion() -> None:
    _log("ETAPA 2 — EXTRACCIÓN")
    extraer_todos()


def etapa_proceso(anio: int) -> None:
    _log("ETAPA 3 — PROCESO")

    # Cuadros de pago potencia
    salida_cp = PROC_POTENCIA / f"CP_Potencia_{str(anio)[-2:]}_pre.xlsx"
    crea_cp_potencia(RAW_CP_POTENCIA, salida_cp)
    print("✓ Cuadros de pago potencia procesados.")

    # CMg promedio horario
    calcula_cmg_promedio_horario(RAW_CMG, PROC_CMG)
    print("✓ CMg promedio horario calculado.")

def etapa_limpieza() -> None:
    _log("ETAPA 5 — LIMPIEZA")

    carpetas = [
        DESC_CP_POTENCIA,
        DESC_SSCC,
        DESC_CMG,
        DESC_NC,
    ]

    total = 0
    for carpeta in carpetas:
        if not carpeta.exists():
            continue
        for archivo in carpeta.iterdir():
            if archivo.is_file():
                archivo.unlink()
                print(f"  eliminado: {archivo.relative_to(BASE_DIR)}")
                total += 1

    print(f"✓ {total} archivo(s) eliminado(s).")

# ── Main ──────────────────────────────────────────────────────────────────────

def main() -> None:
    p = argparse.ArgumentParser(
        description="Pipeline completo — Dashboard Mercados Eléctricos"
    )
    p.add_argument("--anio", type=int, required=True,
                   help="Año del mes a procesar (ej: 2026)")
    p.add_argument("--mes",  type=int, required=True,
                   help="Mes a procesar (1-12)")
    p.add_argument("--solo-descargar", action="store_true",
                   help="Solo ejecuta descarga y extracción (omite proceso)")
    p.add_argument("--solo-procesar",  action="store_true",
                   help="Solo ejecuta proceso (omite descarga y extracción)")
    args = p.parse_args()

    if not (1 <= args.mes <= 12):
        print("Error: --mes debe estar entre 1 y 12")
        sys.exit(1)

    _crear_carpetas()

    if args.solo_descargar:
        etapa_descarga(args.anio, args.mes)
        etapa_extraccion()
    elif args.solo_procesar:
        etapa_proceso(args.anio)
        etapa_actualizar_dashboard()
    else:
        etapa_descarga(args.anio, args.mes)
        etapa_extraccion()
        etapa_proceso(args.anio)
        etapa_actualizar_dashboard()
        etapa_limpieza()    # ← solo en pipeline completo

    _log("PIPELINE COMPLETADO")


if __name__ == "__main__":
    main()