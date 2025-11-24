

import os, sys
from datetime import datetime, date, timedelta
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from utils import BROWSER_HEADERS
import requests
from urllib.parse import unquote
from utils import  _probe_ok, _requests_download
from utils import nombre_archivo_transferencias_economicas
from utils import construye_plabacom_url
from utils import log_info, log_warn, log_error

# ======================================================
# Constantes
# ======================================================
ARCHIVOS_NO_ENCONTRADOS: list[str] = []
PREFIJOS = ["03 Bases de Datos"]

def encontrar_mes_disponible_te(anio: int, mes: int, max_retro: int = 12) -> tuple[int, int] | None:
    """Busca hacia atrás hasta 12 meses un mes que tenga '01 Resultados' disponible en S3."""
    for _ in range(max_retro):
        cod_fecha = f"{str(anio)[-2:]}{mes:02d}"
        probe = nombre_archivo_transferencias_economicas("01 Resultados", cod_fecha)
        url = construye_plabacom_url(probe, anio, mes)
        if _probe_ok(url):  # S3 ZIP suele soportar Range/206
            return anio, mes
        anio, mes = ((anio - 1, 12) if mes == 1 else (anio, mes - 1))
    return None

def prioridad_descarga():
    try:
        if sys.platform.startswith("win"):
            import ctypes
            HIGH_PRIORITY_CLASS = 0x00000080
            ctypes.windll.kernel32.SetPriorityClass(
                ctypes.windll.kernel32.GetCurrentProcess(), HIGH_PRIORITY_CLASS
            )
        else:
            os.nice(-5)
    except Exception:
        pass

def descargar_plabacom(url: str, carpeta: Path = Path("data")) -> Path | None:
    """Compat: wrapper sobre _requests_download; si falla, marca en ARCHIVOS_NO_ENCONTRADOS."""
    try:
        return _requests_download(url, carpeta)
    except Exception as e:
        log_error(f"No se pudo descargar {url}: {e}")
        ARCHIVOS_NO_ENCONTRADOS.append(url)
        return None

def descargar_en_paralelo(urls: list[str], max_workers: int = 3, carpeta: Path = Path("data")) -> list[Path]:
    rutas_ok: list[Path] = []
    if not urls:
        return rutas_ok
    log_info(f"Iniciando descargas en paralelo: {len(urls)} archivos, workers={max_workers}")
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        fut_por_url = {ex.submit(descargar_plabacom, url, carpeta): url for url in urls}
        for fut in as_completed(fut_por_url):
            url = fut_por_url[fut]
            try:
                ruta = fut.result()
                if ruta:
                    rutas_ok.append(ruta)
            except Exception as e:
                log_error(f"Fallo inesperado descargando {url}: {e}")
    log_info(f"Descargas finalizadas. OK={len(rutas_ok)} / TOTAL={len(urls)}")
    return rutas_ok


# ======================================================
# Lotes
# ======================================================
def descargar_lote_plabacom(anio: int, mes: int, carpeta: Path = Path("data")):
    inicio_dt = datetime.now()
    log_info(f"Comienza descarga Transferencias Económicas (solicitado {anio}-{mes:02d})")
    hallado = encontrar_mes_disponible_te(anio, mes)
    if not hallado:
        log_error("No se encontró ningún mes disponible para Transferencias.")
        return
    anio_ok, mes_ok = hallado
    if (anio_ok, mes_ok) != (anio, mes):
        log_warn(f"No hay datos para {anio}-{mes:02d}. Usando {anio_ok}-{mes_ok:02d}")

    cod_fecha = f"{str(anio_ok)[-2:]}{mes_ok:02d}"
    prioridad_descarga()
    urls = [construye_plabacom_url(nombre_archivo_transferencias_economicas(p, cod_fecha), anio_ok, mes_ok)
            for p in PREFIJOS]
    descargar_en_paralelo(urls, max_workers=3, carpeta=carpeta)
    if ARCHIVOS_NO_ENCONTRADOS:
        log_warn(f"No descargados ({len(ARCHIVOS_NO_ENCONTRADOS)}):")
        for u in ARCHIVOS_NO_ENCONTRADOS: log_warn(f" - {u}")
    else:
        log_info(f"Transferencias OK en {datetime.now() - inicio_dt}")