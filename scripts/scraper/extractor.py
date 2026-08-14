#!/usr/bin/env python3
"""
extractor.py — Extrae archivos relevantes de los ZIPs descargados
hacia las carpetas raw/, para que los scripts de procesamiento
(crea_cp_potencia.py, cmg_promedio_horario.py) los encuentren.

Ubicar en: scripts/extractor.py
Correr desde la raíz del proyecto:
  python scripts/extractor.py
  python scripts/extractor.py --zip raw/cmg/03 Bases de Datos_2606_BD01.zip
"""
from __future__ import annotations

import io
import re
import sys
import zipfile
from pathlib import Path

# ── UTF-8 ─────────────────────────────────────────────────────────────────────
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def log_info(msg):  print(f"[INFO] {msg}")
def log_warn(msg):  print(f"[WARN] {msg}")
def log_error(msg): print(f"[ERROR] {msg}")


# ── Rutas ─────────────────────────────────────────────────────────────────────
# 3 niveles arriba desde scripts/scraper/ → dash_reporte_mercados/
BASE_DIR = Path(__file__).resolve().parent.parent.parent

CARPETAS_ZIP = [
    BASE_DIR / "data" / "descargados" / "cp_potencia",
    BASE_DIR / "data" / "descargados" / "sscc",
    BASE_DIR / "data" / "descargados" / "cmg",
]

DESTINOS = {
    "cmg":         BASE_DIR / "data" / "raw" / "cmg",
    "cp_potencia": BASE_DIR / "data" / "raw" / "cp_potencia",
    "sscc":        BASE_DIR / "data" / "raw" / "sscc",
}

# ── Reglas de extracción ──────────────────────────────────────────────────────
# (patron_nombre_zip, patron_archivo_interno, clave_destino)
# patron_nombre_zip=None → aplica a cualquier ZIP

REGLAS: list[tuple[re.Pattern | None, re.Pattern, str]] = [

    # CMg mensual: cmg2606_15min_formateado.csv
    # Fuente: 03 Bases de Datos_2606_BD01.zip → procesado por cmg_promedio_horario.py
    (
        re.compile(r"03\s*Bases\s*de\s*Datos", re.IGNORECASE),
        re.compile(r"cmg\d{4}_15min_formateado\.csv$", re.IGNORECASE),
        "cmg",
    ),

    # Suficiencia de potencia: PSuficiencia_Pre*.xlsx
    # Fuente: Balance_Psuf_*.zip → leído por crea_cp_potencia.py
    # NOTA: el ZIP contiene .xlsx — si crea_cp_potencia.py busca .xlsm, ajustar ahí
    (
        re.compile(r"Balance_Psuf", re.IGNORECASE),
        re.compile(r"PSuficiencia_Pre\d+.*\.xlsx?$", re.IGNORECASE),
        "cp_potencia",
    ),

    # Cuadro de pagos SSCC: 1_CUADROS_PAGO_SSCC*.xlsm
    # Fuente: Balance_SSCC_*.zip
    (
        re.compile(r"Balance_SSCC", re.IGNORECASE),
        re.compile(r"1_CUADROS_PAGO_SSCC.*\.xlsm$", re.IGNORECASE),
        "sscc",
    ),

]


# ── Extracción ────────────────────────────────────────────────────────────────

def extraer_zip(zip_path: Path) -> int:
    """Procesa un ZIP y extrae los archivos que coincidan con las reglas."""
    extraidos = 0

    try:
        with zipfile.ZipFile(zip_path) as zf:
            for patron_zip, patron_archivo, destino_key in REGLAS:
                # Filtrar por nombre del ZIP
                if patron_zip and not patron_zip.search(zip_path.name):
                    continue

                carpeta_destino = DESTINOS[destino_key]
                carpeta_destino.mkdir(parents=True, exist_ok=True)

                for nombre_interno in zf.namelist():
                    nombre_limpio = Path(nombre_interno).name
                    if not nombre_limpio:
                        continue
                    if not patron_archivo.search(nombre_limpio):
                        continue

                    destino = carpeta_destino / nombre_limpio
                    if destino.exists():
                        log_warn(f"Ya existe, se omite: {nombre_limpio}")
                        continue

                    log_info(f"Extrayendo: {nombre_limpio} → {destino_key}/")
                    with zf.open(nombre_interno) as src, open(destino, "wb") as dst:
                        dst.write(src.read())
                    extraidos += 1

    except zipfile.BadZipFile:
        log_error(f"ZIP corrupto o inválido: {zip_path.name}")
    except Exception as e:
        log_error(f"Error procesando {zip_path.name}: {e}")

    return extraidos


def extraer_todos() -> None:
    """Busca todos los ZIPs en las carpetas configuradas y los procesa."""
    zips: list[Path] = []
    for carpeta in CARPETAS_ZIP:
        if carpeta.exists():
            zips.extend(sorted(carpeta.glob("*.zip")))

    if not zips:
        log_warn(f"No se encontraron ZIPs en: {[str(c) for c in CARPETAS_ZIP]}")
        return

    log_info(f"Procesando {len(zips)} ZIP(s)...")
    total = 0
    for z in zips:
        log_info(f"→ {z.relative_to(BASE_DIR)}")
        n = extraer_zip(z)
        total += n
        if n == 0:
            log_warn(f"  Sin archivos relevantes en {z.name}")

    log_info(f"Extracción completada: {total} archivo(s) extraído(s)")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    import argparse

    p = argparse.ArgumentParser(
        description="Extractor de archivos desde ZIPs — Dashboard Mercados"
    )
    p.add_argument(
        "--zip",
        type=Path,
        default=None,
        help="Procesar un ZIP específico (default: todos los ZIPs en raw/)",
    )
    args = p.parse_args()

    if args.zip:
        if not args.zip.exists():
            log_error(f"No existe: {args.zip}")
            sys.exit(1)
        n = extraer_zip(args.zip)
        log_info(f"Extraídos: {n} archivo(s)")
    else:
        extraer_todos()


if __name__ == "__main__":
    main()