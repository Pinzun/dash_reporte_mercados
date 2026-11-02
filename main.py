#!/usr/bin/env python3
"""
main.py — Pipeline completo del Dashboard de Mercados Eléctricos
=================================================================
Etapas:
  1. Descarga   → data/descargados/
  2. Extracción → data/raw/
  3. Proceso    → data/processed/
  4. Limpieza   → borra data/descargados/ (solo en el pipeline completo)

El refresh de Power BI se hace manualmente después de correr el pipeline.

Uso:
  python main.py --anio 2026 --mes 6
  python main.py --anio 2026 --mes 6 --solo-procesar   # salta descarga y extracción
  python main.py --anio 2026 --mes 6 --solo-descargar  # solo descarga y extracción

Código de salida: 0 si terminó bien, 1 si hubo error (el .bat lo usa para el color).
"""
from __future__ import annotations

import argparse
import importlib
import sys
import traceback
from calendar import monthrange
from datetime import date
from pathlib import Path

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

# ── Dependencias ──────────────────────────────────────────────────────────────
# módulo a importar → paquete a instalar (versiones de requirements.txt)
DEPENDENCIAS_PROCESO = {
    "pandas":   "pandas==3.0.1",
    "openpyxl": "openpyxl==3.1.5",
}
DEPENDENCIAS_DESCARGA = {
    "requests":          "requests==2.32.5",
    "selenium":          "selenium==4.38.0",
    "webdriver_manager": "webdriver-manager==4.0.2",
}


def verificar_dependencias(dependencias: dict[str, str]) -> bool:
    """Revisa las librerías antes de empezar, para no fallar a mitad del proceso."""
    faltan = []
    for modulo, paquete in dependencias.items():
        try:
            importlib.import_module(modulo)
        except ImportError:
            faltan.append(paquete)
    if faltan:
        print(f"[ERROR] Faltan librerías en este Python ({sys.executable}): {', '.join(faltan)}")
        print("        Instálalas desde cmd o PowerShell de Windows (no desde WSL):")
        print(f"        python -m pip install --user {' '.join(faltan)}")
    return not faltan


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
# Los imports de scripts propios van dentro de cada etapa: así la revisión de
# dependencias corre antes de que falle un import (pandas, requests, selenium).

def etapa_descarga(anio: int, mes: int) -> list[str]:
    """Descarga los insumos del mes. Devuelve la lista de recursos no encontrados."""
    from scripts.scraper import descargador as d

    _log(f"ETAPA 1 — DESCARGA ({anio}-{mes:02d})")

    # Transferencias económicas (contiene el CSV de CMg mensual)
    d.descargar_lote_plabacom(anio, mes, carpeta=DESC_CP_POTENCIA)

    # Suficiencia de potencia
    d.descargar_suficiencia_potencia(anio, mes, carpeta=DESC_CP_POTENCIA)

    # Balance SSCC
    d.descargar_sscc(anio, mes, carpeta=DESC_SSCC)

    # Nivel de contratación
    d.descargar_nivel_contratacion(anio, mes, carpeta=DESC_NC)

    # CMG diario — rango completo del mes
    inicio = date(anio, mes, 1)
    fin    = date(anio, mes, monthrange(anio, mes)[1])
    d.descargar_cmg_rango(inicio, fin, carpeta=DESC_CMG)

    return list(d.ARCHIVOS_NO_ENCONTRADOS)


def etapa_extraccion() -> None:
    from scripts.scraper.extractor import extraer_todos

    _log("ETAPA 2 — EXTRACCIÓN")
    extraer_todos()


def etapa_proceso(anio: int) -> None:
    from scripts.crea_cp_potencia import crea_cp_potencia
    from scripts.cmg_promedio_horario import calcula_cmg_promedio_horario

    _log("ETAPA 3 — PROCESO")

    # Cuadros de pago potencia
    salida_cp = PROC_POTENCIA / f"CP_Potencia_{str(anio)[-2:]}_pre.xlsx"
    crea_cp_potencia(RAW_CP_POTENCIA, salida_cp)
    print("✓ Cuadros de pago potencia procesados.")

    # CMg promedio horario
    calcula_cmg_promedio_horario(RAW_CMG, PROC_CMG)
    print("✓ CMg promedio horario calculado.")


def etapa_limpieza() -> None:
    _log("ETAPA 4 — LIMPIEZA")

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

def _parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Pipeline completo — Dashboard Mercados Eléctricos"
    )
    p.add_argument("--anio", type=int, required=True,
                   help="Año del mes a procesar (ej: 2026)")
    p.add_argument("--mes",  type=int, required=True,
                   help="Mes a procesar (1-12)")
    grupo = p.add_mutually_exclusive_group()
    grupo.add_argument("--solo-descargar", action="store_true",
                       help="Solo ejecuta descarga y extracción (omite proceso)")
    grupo.add_argument("--solo-procesar",  action="store_true",
                       help="Solo ejecuta proceso (omite descarga y extracción)")
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    """Devuelve el código de salida: 0 OK, 1 error."""
    try:
        args = _parse_args(argv)
    except SystemExit as e:          # argparse: argumentos inválidos
        return 0 if e.code == 0 else 1

    if not (1 <= args.mes <= 12):
        print(f"[ERROR] --mes debe estar entre 1 y 12 (se recibió {args.mes}).")
        return 1
    if not (2000 <= args.anio <= date.today().year + 1):
        print(f"[ERROR] --anio fuera de rango (se recibió {args.anio}).")
        return 1

    descarga = not args.solo_procesar
    proceso  = not args.solo_descargar

    dependencias = {}
    if descarga:
        dependencias |= DEPENDENCIAS_DESCARGA
    if proceso:
        dependencias |= DEPENDENCIAS_PROCESO
    if not verificar_dependencias(dependencias):
        return 1

    _crear_carpetas()
    no_encontrados: list[str] = []

    try:
        if descarga:
            no_encontrados = etapa_descarga(args.anio, args.mes)
            etapa_extraccion()
        if proceso:
            etapa_proceso(args.anio)
        if descarga and proceso:
            etapa_limpieza()    # ← solo en pipeline completo
    except KeyboardInterrupt:
        print("\n[ERROR] Proceso interrumpido por el usuario.")
        return 1
    except Exception:
        traceback.print_exc()
        print("\n[ERROR] El pipeline se detuvo por un error (ver detalle arriba).")
        return 1

    if no_encontrados:
        print(f"\n[AVISO] {len(no_encontrados)} recurso(s) no encontrado(s) en la descarga:")
        for r in no_encontrados:
            print(f"        - {r}")
        print("        Pueden no estar publicados aún. Revisa si el dashboard requiere ese mes.")

    _log("PIPELINE COMPLETADO")
    return 0


if __name__ == "__main__":
    sys.exit(main())
