#!/usr/bin/env python3
"""
descargador.py
==============
Descarga los insumos del dashboard de mercados y los deja en data/raw/<fuente>/:

  PLABACOM (S3) — se extrae solo el archivo necesario de cada ZIP (ver extractor.py):
    - Transferencias económicas (03 Bases de Datos) → raw/cmg/cmgAAMM_15min_formateado.csv
    - Balance de potencia (Balance_Psuf, def o pre)  → raw/cp_potencia/BPre Cuadro de Pago_*.xlsm
                                                       y raw/psuf/PSuficiencia_PreAAMM_*.xlsx
    - Balance SSCC (def)                             → raw/sscc/1_CUADROS_PAGO_SSCC_AAMM_def.xlsm

  Coordinador.cl (wp-content):
    - Nivel de contratación (Excel mensual)          → raw/nivel_contratacion/
    - CMG Real (ZIPs diarios; no los usa el pipeline, solo CLI)

Uso CLI (desde la carpeta del proyecto):
  python -m scripts.scraper.descargador te    --anio 2026 --mes 6
  python -m scripts.scraper.descargador psuf  --anio 2026 --mes 6
  python -m scripts.scraper.descargador psuf-informes --desde 2026-01 --hasta 2026-11
  python -m scripts.scraper.descargador sscc  --anio 2026 --mes 6
  python -m scripts.scraper.descargador nc    --anio 2026 --mes 6
  python -m scripts.scraper.descargador cmg   --inicio 2026-06-01 --fin 2026-06-30
"""
from __future__ import annotations

import os
import sys
from calendar import monthrange
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import quote, unquote

import pandas as pd
import requests

from scripts.comun import DESCARGADOS_DIR, raw_dir
from scripts.scraper.extractor import extraer_desde_url
from scripts.scraper.utils import (
    BROWSER_HEADERS,
    log_error,
    log_info,
    log_warn,
    _probe_ok,
    _requests_download,
    _dir_referer,
    _normalize_coordinador_host as _normalize_host,
    _carpeta_mes,
    nombre_archivo_transferencias_economicas,
    construye_plabacom_url,
)
from scripts.scraper.browser_session import _BrowserSession

# ======================================================
# Estado global
# ======================================================
ARCHIVOS_NO_ENCONTRADOS: list[str] = []

# ======================================================
# Constantes
# ======================================================
PREFIJOS_TE = ["03 Bases de Datos"]

MESES_ABREV = {
    1: "ene",  2: "feb",  3: "mar",  4: "abr",
    5: "may",  6: "jun",  7: "jul",  8: "ago",
    9: "sep", 10: "oct", 11: "nov", 12: "dic",
}


# ======================================================
# Helpers genéricos
# ======================================================

def _prioridad_descarga() -> None:
    """Sube la prioridad del proceso en el SO."""
    try:
        if sys.platform.startswith("win"):
            import ctypes
            ctypes.windll.kernel32.SetPriorityClass(
                ctypes.windll.kernel32.GetCurrentProcess(), 0x00000080
            )
        else:
            os.nice(-5)
    except Exception:
        pass


def _add_months(d: date, delta: int) -> date:
    """Suma o resta meses a una fecha sin salirse del rango del mes destino."""
    y, m = d.year, d.month + delta
    y += (m - 1) // 12
    m = ((m - 1) % 12) + 1
    return date(y, m, min(d.day, monthrange(y, m)[1]))


def _descargar_en_paralelo(
    urls: list[str],
    carpeta: Path,
    max_workers: int = 3,
) -> list[Path]:
    """Descarga una lista de URLs en paralelo con requests."""
    rutas_ok: list[Path] = []
    no_encontrados: list[str] = []

    if not urls:
        return rutas_ok

    log_info(f"Descargando {len(urls)} archivo(s) en paralelo (workers={max_workers})...")

    def _bajar(url: str) -> Path | None:
        try:
            return _requests_download(url, carpeta)
        except Exception as e:
            log_error(f"No se pudo descargar {url}: {e}")
            no_encontrados.append(url)
            return None

    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        futuros = {ex.submit(_bajar, url): url for url in urls}
        for fut in as_completed(futuros):
            try:
                ruta = fut.result()
                if ruta:
                    rutas_ok.append(ruta)
            except Exception as e:
                log_error(f"Fallo inesperado: {e}")

    ARCHIVOS_NO_ENCONTRADOS.extend(no_encontrados)
    log_info(f"OK={len(rutas_ok)} / TOTAL={len(urls)}")
    return rutas_ok


def _descargar_bloque_con_fallback(
    urls: list[str],
    carpeta: Path,
    max_workers: int = 3,
    headless: bool = False,
) -> list[Path]:
    """
    Descarga con requests. Si el primer recurso devuelve 403,
    usa Chrome para todo el bloque.
    """
    if not urls:
        return []

    try:
        with requests.Session() as s:
            s.headers.update(BROWSER_HEADERS)
            r = s.get(_normalize_host(urls[0]), timeout=15, stream=True)
            primer_status = r.status_code
    except Exception:
        primer_status = None

    if primer_status == 403:
        log_warn("403 detectado — usando Chrome para todo el bloque.")
        ok: list[Path] = []
        with _BrowserSession(carpeta, headless=headless) as br:
            for u in urls:
                dest = carpeta / unquote(u.split("/")[-1])
                if dest.exists():
                    log_warn(f"Ya existe, se omite (Chrome): {dest.name}")
                    ok.append(dest)
                    continue
                p = br.descargar(u)
                if p:
                    ok.append(p)
                else:
                    log_warn(f"Sin archivo para: {u}")
        return ok

    return _descargar_en_paralelo(urls, carpeta, max_workers)


def _buscar_mes_disponible(
    anio: int,
    mes: int,
    fn_probe_url,
    max_retro: int = 12,
) -> tuple[int, int] | None:
    """
    Busca hacia atrás el mes más reciente disponible usando fn_probe_url(anio, mes).
    Retorna (anio, mes) o None si no encuentra nada.
    """
    for _ in range(max_retro):
        if _probe_ok(fn_probe_url(anio, mes)):
            return anio, mes
        anio, mes = (anio - 1, 12) if mes == 1 else (anio, mes - 1)
    return None


# ======================================================
# PLABACOM — Transferencias económicas
# ======================================================

def descargar_lote_plabacom(
    anio: int,
    mes: int,
    base: Path | None = None,
    max_retro: int = 0,
) -> list[Path]:
    """
    Extrae el CSV de CMg 15 minutos desde el ZIP "03 Bases de Datos" de
    transferencias económicas (Energia/Definitivo) → raw/cmg/.

    Solo el mes pedido (max_retro=0). Con max_retro>0 busca hacia atrás,
    pero avisa: usar otro mes puede confundir la actualización.
    """
    inicio = datetime.now()
    log_info(f"Transferencias económicas (CMg) — {anio}-{mes:02d}...")

    def _url(a: int, m: int, prefijo: str) -> str:
        cod = f"{str(a)[-2:]}{m:02d}"
        return construye_plabacom_url(nombre_archivo_transferencias_economicas(prefijo, cod), a, m)

    hallado = _buscar_mes_disponible(anio, mes, lambda a, m: _url(a, m, PREFIJOS_TE[0]), max_retro + 1)
    if not hallado:
        log_warn(f"No publicado aún o no encontrado: '{PREFIJOS_TE[0]}' para {anio}-{mes:02d} (Energia/Definitivo).")
        ARCHIVOS_NO_ENCONTRADOS.append(f"CMg (03 Bases de Datos) {anio}-{mes:02d}")
        return []

    anio_ok, mes_ok = hallado
    if (anio_ok, mes_ok) != (anio, mes):
        log_warn(f"No hay datos para {anio}-{mes:02d}. Usando {anio_ok}-{mes_ok:02d}.")

    _prioridad_descarga()
    salidas: list[Path] = []
    for p in PREFIJOS_TE:
        salidas += extraer_desde_url(_url(anio_ok, mes_ok, p), base)
    log_info(f"Transferencias OK en {datetime.now() - inicio}")
    return salidas


# ======================================================
# PLABACOM — Suficiencia de potencia
# ======================================================

ESTADOS_PLABACOM = (("Definitivo", "def"), ("Preliminar", "pre"))


def _psuf_url(anio: int, mes: int, version: int = 1, estado: str = "Definitivo") -> str:
    sufijo = dict(ESTADOS_PLABACOM)[estado]
    cod    = f"{str(anio)[-2:]}{mes:02d}"
    nombre = f"Balance_Psuf_{cod}_{sufijo}.zip"
    path   = f"PLABACOM/{anio}/{_carpeta_mes(mes)}/Potencia/{estado}/v_{version}/{nombre}"
    return f"https://cen-plabacom.s3.amazonaws.com/{quote(path, safe='/')}"


def _buscar_version(fn_url, max_version: int, etiqueta: str) -> str | None:
    """Prueba Definitivo y luego Preliminar, de la versión más alta a la v_1."""
    for estado, _ in ESTADOS_PLABACOM:
        for v in range(max_version, 0, -1):
            url = fn_url(estado, v)
            if _probe_ok(url):
                log_info(f"[{etiqueta}] → {estado} v_{v} disponible")
                return url
    return None


def descargar_suficiencia_potencia(
    anio: int,
    mes: int,
    base: Path | None = None,
    max_version: int = 5,
) -> list[Path]:
    """
    Extrae desde el ZIP Balance_Psuf del mes:
      - el cuadro de pago (BPre Cuadro de Pago_*.xlsm) → raw/cp_potencia/
      - la potencia de suficiencia por central (InformeSUF* o PSuficiencia_*) → raw/psuf/
    Usa el Definitivo si existe; si no, el Preliminar (versión más alta).
    """
    log_info(f"Balance de potencia — {anio}-{mes:02d}...")
    url = _buscar_version(lambda e, v: _psuf_url(anio, mes, v, e), max_version, f"psuf {anio}-{mes:02d}")
    if not url:
        log_warn(f"No publicado aún o no encontrado: balance de potencia para {anio}-{mes:02d}.")
        ARCHIVOS_NO_ENCONTRADOS.append(f"Balance_Psuf {anio}-{mes:02d}")
        return []
    return extraer_desde_url(url, base)


def descargar_informes_psuf(desde: str, hasta: str, base: Path | None = None,
                            max_version: int = 5) -> list[Path]:
    """
    Solo la potencia de suficiencia por central, para un rango de meses ('AAAA-MM').
    Sirve para completar meses anteriores: desde 2026 el acumulado del año los usa todos.
    """
    salidas: list[Path] = []
    for p in pd.period_range(desde, hasta, freq="M"):
        url = _buscar_version(lambda e, v: _psuf_url(p.year, p.month, v, e), max_version, f"psuf {p}")
        if url:
            salidas += extraer_desde_url(url, base, destinos=("psuf",))
        else:
            log_warn(f"No publicado aún o no encontrado: balance de potencia para {p}.")
            ARCHIVOS_NO_ENCONTRADOS.append(f"Balance_Psuf {p}")
    return salidas


# ======================================================
# PLABACOM — Balance SSCC
# ======================================================

def _sscc_url(anio: int, mes: int, version: int = 1) -> str:
    abrev  = MESES_ABREV[mes]
    nombre = f"Balance_SSCC_{anio}_{abrev}_def.zip"
    path   = f"PLABACOM/{anio}/{_carpeta_mes(mes)}/SSCC/Definitivo/v_{version}/{nombre}"
    return f"https://cen-plabacom.s3.amazonaws.com/{quote(path, safe='/')}"


def descargar_sscc(
    anio: int,
    mes: int,
    base: Path | None = None,
    max_version: int = 5,
) -> list[Path]:
    """
    Extrae 1_CUADROS_PAGO_SSCC_AAMM_def.xlsm del ZIP Balance_SSCC (Definitivo,
    versión más alta) → raw/sscc/. Solo definitivo, como el dashboard hasta ahora.
    """
    log_info(f"Balance SSCC — {anio}-{mes:02d}...")

    url_encontrada = None
    for v in range(max_version, 0, -1):
        url = _sscc_url(anio, mes, version=v)
        if _probe_ok(url):
            log_info(f"[sscc] {anio}-{mes:02d} → v_{v} disponible")
            url_encontrada = url
            break

    if not url_encontrada:
        log_warn(f"No publicado aún o no encontrado: balance SSCC definitivo para {anio}-{mes:02d}.")
        ARCHIVOS_NO_ENCONTRADOS.append(f"Balance_SSCC {anio}-{mes:02d}")
        return []

    return extraer_desde_url(url_encontrada, base)


# ======================================================
# Coordinador.cl — Nivel de contratación
# ======================================================

def _nivel_contratacion_url(anio: int, mes: int, version: int | None = 1) -> str:
    """
    El archivo del mes MM/YYYY se publica en la carpeta del mes siguiente.
    Ejemplos:
      /2026/07/Nivel-de-Contratacion-2606-v2.xlsx
      /2026/10/Nivel-de-Contratacion-2609.xlsx   (sin sufijo de versión)
    """
    publicacion = _add_months(date(anio, mes, 1), 1)
    sufijo = f"-v{version}" if version else ""
    nombre = f"Nivel-de-Contratacion-{anio % 100:02d}{mes:02d}{sufijo}.xlsx"
    return _normalize_host(
        f"https://www.coordinador.cl/wp-content/uploads"
        f"/{publicacion:%Y/%m}/{nombre}"
    )



def _resolver_nc_url(anio: int, mes: int, max_version: int = 5) -> str | None:
    """Busca la versión más alta (v_max → v1) y, si no hay, el archivo sin sufijo."""
    candidatos = [*range(max_version, 0, -1), None]
    with requests.Session() as s:
        s.headers.update(BROWSER_HEADERS)
        try:
            s.get("https://www.coordinador.cl/", timeout=8)
        except Exception:
            pass
        for v in candidatos:
            url = _nivel_contratacion_url(anio, mes, version=v)
            try:
                with s.get(url, timeout=12, stream=True,
                           headers={"Referer": _dir_referer(url)}) as r:
                    if r.status_code in (200, 206, 403):
                        etiqueta = f"v{v}" if v else "sin versión"
                        log_info(f"[nc] {anio}-{mes:02d} → {etiqueta} (status={r.status_code})")
                        return url
            except Exception:
                continue
    return None


def descargar_nivel_contratacion(
    anio: int,
    mes: int,
    base: Path | None = None,
    max_version: int = 5,
) -> list[Path]:
    """Descarga el Excel de Nivel de Contratación (versión más alta) → raw/nivel_contratacion/."""
    log_info(f"Nivel de Contratación — {anio}-{mes:02d}...")
    url = _resolver_nc_url(anio, mes, max_version=max_version)
    if not url:
        log_warn(f"No publicado aún o no encontrado: Nivel de Contratación para {anio}-{mes:02d}.")
        ARCHIVOS_NO_ENCONTRADOS.append(f"Nivel de contratación {anio}-{mes:02d}")
        return []
    return _descargar_bloque_con_fallback([url], raw_dir("nivel_contratacion", base), max_workers=1)


# ======================================================
# Coordinador.cl — CMG Real (ZIPs diarios)
# ======================================================

def _cmg_url(d: date, month_shift: int = 0) -> str:
    folder = _add_months(d, month_shift)
    ymd    = d.strftime("%y%m%d")
    return _normalize_host(
        f"https://www.coordinador.cl/wp-content/uploads"
        f"/{folder:%Y/%m}/Antecedentes_CMG_Real_def_{ymd}.zip"
    )


def _cmg_url_v2(d: date, month_shift: int = 0) -> str:
    """Variante con sufijo _v2 — algunos meses el coordinador usa este nombre."""
    folder = _add_months(d, month_shift)
    ymd    = d.strftime("%y%m%d")
    return _normalize_host(
        f"https://www.coordinador.cl/wp-content/uploads"
        f"/{folder:%Y/%m}/Antecedentes_CMG_Real_def_v2_{ymd}.zip"
    )


def _resolver_cmg_url(d: date, max_shift: int = 2) -> str | None:
    """
    Prueba variantes de URL para un día (con/_sin _v2, con shift de mes).
    Retorna la primera que responde 200/206/403, o None.
    403 se incluye porque _descargar_bloque_con_fallback lo maneja con Chrome.
    """
    with requests.Session() as s:
        s.headers.update(BROWSER_HEADERS)
        try:
            s.get("https://www.coordinador.cl/", timeout=8)
        except Exception:
            pass
        for shift in range(0, max_shift + 1):
            for url in [_cmg_url(d, shift), _cmg_url_v2(d, shift)]:
                try:
                    r = s.get(
                        _normalize_host(url),
                        timeout=12,
                        stream=True,
                        headers={"Referer": _dir_referer(url)},
                    )
                    if r.status_code in (200, 206, 403):
                        log_info(
                            f"[cmg] {d} → shift+{shift} "
                            f"status={r.status_code}: {url.split('/')[-1]}"
                        )
                        return url
                except Exception:
                    continue
    log_warn(f"[cmg] {d} — no se encontró URL válida.")
    return None


def descargar_cmg_rango(
    inicio: date,
    fin: date,
    carpeta: Path = Path("raw/cmg"),
    max_workers: int = 4,
    max_shift: int = 2,
) -> None:
    """
    Descarga ZIPs de CMG Real para un rango de fechas.
    Los ZIPs son la fuente para generar cmg_AAMM_15min_formateado,
    que luego procesa cmg_promedio_horario.py.
    """
    dias = [inicio + timedelta(days=i) for i in range((fin - inicio).days + 1)]
    log_info(f"Resolviendo URLs CMG para {len(dias)} días...")

    urls: list[str] = []
    for d in dias:
        url = _resolver_cmg_url(d, max_shift=max_shift)
        if url:
            urls.append(url)
        else:
            ARCHIVOS_NO_ENCONTRADOS.append(f"CMG_{d}")

    _descargar_bloque_con_fallback(urls, carpeta, max_workers=max_workers)


# ======================================================
# CLI
# ======================================================

def main():
    import argparse

    p = argparse.ArgumentParser(description="Descargador — Dashboard Mercados")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_te = sub.add_parser("te", help="CMg desde transferencias económicas PLABACOM (mes)")
    p_te.add_argument("--anio",        type=int,  required=True)
    p_te.add_argument("--mes",         type=int,  required=True)
    p_te.add_argument("--max-retro",   type=int,  default=0)

    p_psuf = sub.add_parser("psuf", help="Cuadro de pago y potencia de suficiencia PLABACOM (mes)")
    p_psuf.add_argument("--anio",        type=int,  required=True)
    p_psuf.add_argument("--mes",         type=int,  required=True)
    p_psuf.add_argument("--max-version", type=int,  default=5)

    p_inf = sub.add_parser("psuf-informes", help="Solo potencia de suficiencia por central (rango de meses)")
    p_inf.add_argument("--desde",        type=str,  required=True, help="AAAA-MM")
    p_inf.add_argument("--hasta",        type=str,  required=True, help="AAAA-MM")
    p_inf.add_argument("--max-version",  type=int,  default=5)

    p_sscc = sub.add_parser("sscc", help="Cuadro de pagos SSCC PLABACOM (mes)")
    p_sscc.add_argument("--anio",        type=int,  required=True)
    p_sscc.add_argument("--mes",         type=int,  required=True)
    p_sscc.add_argument("--max-version", type=int,  default=5)

    p_nc = sub.add_parser("nc", help="Nivel de Contratación coordinador.cl (mes)")
    p_nc.add_argument("--anio",          type=int,  required=True)
    p_nc.add_argument("--mes",           type=int,  required=True)
    p_nc.add_argument("--max-version",   type=int,  default=5)

    p_cmg = sub.add_parser("cmg", help="CMG Real ZIPs diarios coordinador.cl (rango; no lo usa el pipeline)")
    p_cmg.add_argument("--inicio",       type=str,  required=True, help="YYYY-MM-DD")
    p_cmg.add_argument("--fin",          type=str,  required=True, help="YYYY-MM-DD")
    p_cmg.add_argument("--carpeta", type=Path, default=DESCARGADOS_DIR / "cmg_diario")
    p_cmg.add_argument("--workers",      type=int,  default=4)
    p_cmg.add_argument("--max-shift",    type=int,  default=2)

    args = p.parse_args()

    if args.cmd == "te":
        descargar_lote_plabacom(args.anio, args.mes, max_retro=args.max_retro)
    elif args.cmd == "psuf":
        descargar_suficiencia_potencia(args.anio, args.mes, max_version=args.max_version)
    elif args.cmd == "psuf-informes":
        descargar_informes_psuf(args.desde, args.hasta, max_version=args.max_version)
    elif args.cmd == "sscc":
        descargar_sscc(args.anio, args.mes, max_version=args.max_version)
    elif args.cmd == "nc":
        descargar_nivel_contratacion(args.anio, args.mes, max_version=args.max_version)
    elif args.cmd == "cmg":
        ini = datetime.strptime(args.inicio, "%Y-%m-%d").date()
        fin = datetime.strptime(args.fin,    "%Y-%m-%d").date()
        descargar_cmg_rango(ini, fin, args.carpeta, args.workers, args.max_shift)

    if ARCHIVOS_NO_ENCONTRADOS:
        log_warn(f"No descargados ({len(ARCHIVOS_NO_ENCONTRADOS)}):")
        for u in ARCHIVOS_NO_ENCONTRADOS:
            log_warn(f"  - {u}")


if __name__ == "__main__":
    main()