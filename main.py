#!/usr/bin/env python3
"""
main.py — Pipeline del Dashboard de Mercados Eléctricos
========================================================
Etapas:
  1. Descarga  → data/raw/<fuente>/   (PLABACOM y coordinador.cl; solo el archivo
                                       necesario de cada ZIP)
  2. Proceso   → data/final/<fuente>/ (CSV por año; solo se reemplazan los meses
                                       que llegan). Antes se respalda data/final
                                       en la carpeta temporal local.
  3. Validación (scripts/validar_salidas.py). Si hay [ERROR] o se interrumpe,
                se restaura data/final y los insumos quedan en data/raw.
                Si pasa, los insumos se mueven a data/raw/<fuente>/procesados/.
  4. Limpieza  → borra ZIPs completos de data/descargados/ (solo si hubo que bajarlos)

Insumo manual: reliquidación anual de suficiencia (InformeSUFAA_DEF*.xlsx) en data/raw/psuf/.
El refresh de Power BI se hace manualmente después de correr el pipeline.

Uso:
  python main.py --anio 2026 --mes 9                  # descarga + proceso
  python main.py --anio 2026 --mes 9 --solo-descargar
  python main.py --solo-procesar                      # procesa lo que haya en data/raw

Código de salida: 0 si terminó bien, 1 si hubo error (el .bat lo usa para el color).
"""
from __future__ import annotations

import argparse
import importlib
import shutil
import sys
import tempfile
import traceback
from datetime import date
from pathlib import Path

BASE_DIR = Path(__file__).parent

# Si un control bloqueante de validar_salidas falla, data/final vuelve a como
# estaba antes de la corrida (Power BI no ve datos dañados).
RESTAURAR_SI_FALLA_VALIDACION = True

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


def _log(msg: str) -> None:
    print(f"\n{'='*60}\n  {msg}\n{'='*60}")


# ── Etapas del pipeline ───────────────────────────────────────────────────────
# Los imports de scripts propios van dentro de cada etapa: así la revisión de
# dependencias corre antes de que falle un import (pandas, requests, selenium).

def etapa_descarga(anio: int, mes: int, data_dir: Path | None = None) -> list[str]:
    """Descarga los insumos del mes a data/raw/. Devuelve los recursos no encontrados."""
    from scripts.scraper import descargador as d

    _log(f"ETAPA 1 — DESCARGA ({anio}-{mes:02d})")
    d.ARCHIVOS_NO_ENCONTRADOS.clear()
    d.descargar_lote_plabacom(anio, mes, data_dir)         # CMg (03 Bases de Datos)
    d.descargar_suficiencia_potencia(anio, mes, data_dir)  # Cuadro de pago y potencia de suficiencia
    d.descargar_sscc(anio, mes, data_dir)                  # Cuadro de pagos SSCC
    d.descargar_nivel_contratacion(anio, mes, data_dir)    # Nivel de contratación
    return list(d.ARCHIVOS_NO_ENCONTRADOS)


def etapa_proceso(data_dir: Path | None = None) -> list[Path]:
    """Procesa data/raw → data/final. Devuelve los insumos usados (aún en data/raw)."""
    from scripts.prepara_cmg import preparar_cmg
    from scripts.prepara_cp_potencia import preparar_cp_potencia
    from scripts.prepara_nivel_contratacion import preparar_nivel_contratacion
    from scripts.prepara_psuf import preparar_psuf
    from scripts.prepara_sscc import preparar_sscc

    _log("ETAPA 2 — PROCESO")
    insumos: list[Path] = []
    for nombre, fn in (
        ("Costos marginales", preparar_cmg),
        ("Cuadros de pago potencia", preparar_cp_potencia),
        ("Potencia de suficiencia", preparar_psuf),
        ("Cuadros de pago SSCC", preparar_sscc),
        ("Nivel de contratación", preparar_nivel_contratacion),
    ):
        print(f"\n--- {nombre} ---")
        insumos += fn(data_dir, mover=False)   # se mueven a procesados/ solo si la validación pasa
    return insumos


def procesar_y_validar(data_dir: Path | None = None) -> bool:
    """
    Respalda data/final, procesa, valida y:
      - si todo está bien: mueve los insumos a procesados/ y borra el respaldo;
      - si falla o se interrumpe: restaura data/final y deja los insumos en data/raw
        para poder corregir y volver a correr.
    """
    from scripts.comun import DATA_DIR, mover_a_procesados
    from scripts.validar_salidas import respaldar_final, restaurar_final, validar_salidas

    # Respaldo en la carpeta temporal local, fuera de OneDrive: una carpeta
    # sincronizada puede quedar bloqueada (WinError 5) mientras OneDrive la sube.
    final_dir = (data_dir or DATA_DIR) / "final"
    respaldo_dir = Path(tempfile.mkdtemp(prefix="dash_mercados_respaldo_"))
    respaldar_final(final_dir, respaldo_dir)
    try:
        insumos = etapa_proceso(data_dir)
    except BaseException:   # incluye Ctrl+C
        print("\n[ERROR] El procesamiento se interrumpió; se restaura data/final.")
        restaurar_final(final_dir, respaldo_dir)
        raise

    _log("ETAPA 3 — VALIDACIÓN")
    if validar_salidas(data_dir):
        mover_a_procesados(insumos)
        shutil.rmtree(respaldo_dir, ignore_errors=True)
        return True

    print("\n[ERROR] La validación encontró errores bloqueantes (ver [ERROR] arriba).")
    if RESTAURAR_SI_FALLA_VALIDACION:
        restaurar_final(final_dir, respaldo_dir)
        shutil.rmtree(respaldo_dir, ignore_errors=True)
        print("        data/final quedó como antes de esta corrida y los insumos siguen en data/raw.")
        print("        No refresques Power BI con esta corrida.")
    else:
        print(f"        data/final NO se restauró. Respaldo en: {respaldo_dir}")
    return False


def etapa_limpieza(data_dir: Path | None = None) -> None:
    from scripts.comun import DATA_DIR

    _log("ETAPA 4 — LIMPIEZA")
    descargados = (data_dir or DATA_DIR) / "descargados"
    total = 0
    for archivo in descargados.rglob("*") if descargados.exists() else []:
        if archivo.is_file():
            archivo.unlink()
            print(f"  eliminado: {archivo.name}")
            total += 1
    print(f"✓ {total} archivo(s) eliminado(s).")


# ── Main ──────────────────────────────────────────────────────────────────────

def _parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Pipeline — Dashboard Mercados Eléctricos")
    p.add_argument("--anio", type=int, help="Año del mes a descargar (ej: 2026)")
    p.add_argument("--mes",  type=int, help="Mes a descargar (1-12)")
    grupo = p.add_mutually_exclusive_group()
    grupo.add_argument("--solo-descargar", action="store_true",
                       help="Solo descarga a data/raw (no procesa)")
    grupo.add_argument("--solo-procesar",  action="store_true",
                       help="Solo procesa lo que haya en data/raw (no descarga; no pide año ni mes)")
    return p.parse_args(argv)


def main(argv: list[str] | None = None, data_dir: Path | None = None) -> int:
    """Devuelve el código de salida: 0 OK, 1 error. `data_dir` solo para pruebas."""
    try:
        args = _parse_args(argv)
    except SystemExit as e:          # argparse: argumentos inválidos o --help
        return 0 if e.code == 0 else 1

    descarga = not args.solo_procesar
    proceso  = not args.solo_descargar

    if descarga:
        if args.anio is None or args.mes is None:
            print("[ERROR] Para descargar hay que indicar --anio y --mes "
                  "(o usar --solo-procesar).")
            return 1
        if not (1 <= args.mes <= 12):
            print(f"[ERROR] --mes debe estar entre 1 y 12 (se recibió {args.mes}).")
            return 1
        if not (2000 <= args.anio <= date.today().year + 1):
            print(f"[ERROR] --anio fuera de rango (se recibió {args.anio}).")
            return 1

    dependencias = dict(DEPENDENCIAS_PROCESO)    # comun.py usa pandas también al descargar
    if descarga:
        dependencias |= DEPENDENCIAS_DESCARGA
    if not verificar_dependencias(dependencias):
        return 1

    from scripts.comun import asegurar_carpetas
    asegurar_carpetas(data_dir)
    no_encontrados: list[str] = []

    try:
        if descarga:
            no_encontrados = etapa_descarga(args.anio, args.mes, data_dir)
        if proceso and not procesar_y_validar(data_dir):
            return 1
        if descarga:
            etapa_limpieza(data_dir)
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
