#!/usr/bin/env python3
from __future__ import annotations

# --- stdlib ---
import os, sys, socket
from pathlib import Path
from urllib.parse import quote, unquote, urlparse

# --- terceros ---
import requests

#---scripts propios---
from scraper.scraper_plabacom import descargar_lote_plabacom
from scraper.utils import BROWSER_HEADERS

from scraper.utils import log_error, log_info, log_warn
from scraper.browser_session import _BrowserSession
from scraper.scraper_plabacom import descargar_en_paralelo

ARCHIVOS_NO_ENCONTRADOS: list[str] = []

"""
Descargador KISS:
- Transferencias económicas (PLABACOM/S3)
- Vertimientos (wp-content)
- CMG Real (wp-content, por día)
- Costos Variables (wp-content, por día)

Estrategia:
1) Construir URL determinística.
2) Intentar con requests (Session + headers, referer).
3) Si coordinador.cl devuelve 403 en el bloque → abrir UN solo Chrome y bajar TODO el bloque.
"""

# ======================================================
# UTF-8 seguro y logs simples
# ======================================================
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# ======================================================
# Constantes
# ======================================================
MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}

def _carpeta_mes(mes: int | str) -> str:
    if isinstance(mes, str):
        mes = int(mes)
    return f"{mes:02d}_{MESES_ES[mes]}"

# ======================================================
# Headers tipo navegador + utilidades
# ======================================================

def _normalize_coordinador_host(url: str) -> str:
    """Fuerza www.coordinador.cl (evita www2 o host sin www)."""
    try:
        p = urlparse(url)
        host = p.netloc
        new = url
        if host.startswith("www2.coordinador.cl"):
            new = url.replace("://www2.coordinador.cl", "://www.coordinador.cl", 1)
        elif host == "coordinador.cl":
            new = url.replace("://coordinador.cl", "://www.coordinador.cl", 1)
        return new
    except Exception:
        return url

def _coordinador_variants(url: str) -> list[str]:
    """No genera variantes; normaliza a www y retorna una sola opción (KISS)."""
    return [_normalize_coordinador_host(url)]

def _dir_referer(url: str) -> str:
    """Devuelve la carpeta del recurso como Referer."""
    try:
        p = urlparse(url)
        dir_path = "/".join(p.path.split("/")[:-1]) + "/"
        return f"{p.scheme}://{p.netloc}{dir_path}"
    except Exception:
        return "https://www.coordinador.cl/"

def _probe_ok(url: str, timeout: int = 12) -> bool:
    """Prueba existencia con GET parcial (solo si el server soporta Range). Útil para ZIP en S3/WordPress."""
    try:
        with requests.Session() as s:
            s.headers.update(BROWSER_HEADERS)
            r = s.get(url, headers={"Range": "bytes=0-0"}, timeout=timeout, stream=True)
            return r.status_code in (200, 206)
    except Exception:
        return False


# ======================================================
# Descarga con requests (unitaria) y en paralelo
# ======================================================
def _requests_download(url: str, carpeta: Path) -> Path | None:
    """Descarga un archivo con requests. Devuelve Path o None."""
    carpeta.mkdir(parents=True, exist_ok=True)
    nombre = unquote(url.split("/")[-1])
    ruta = carpeta / nombre
    if ruta.exists():
        log_warn(f"Ya existe, se omite: {ruta}")
        return ruta

    with requests.Session() as s:
        s.headers.update(BROWSER_HEADERS)
        candidates = _coordinador_variants(url) if "coordinador.cl" in url else [url]
        last_err: Exception | None = None
        for candidate in candidates:
            headers = {}
            if "coordinador.cl" in candidate:
                headers["Referer"] = _dir_referer(candidate)
                try:
                    s.get("https://www.coordinador.cl/", timeout=10, allow_redirects=True)
                except Exception:
                    pass
            elif not _probe_ok(candidate):
                log_warn(f"No se confirmó existencia (probe). Intentando GET: {candidate}")

            log_info(f"Descargando: {candidate}")
            try:
                with s.get(candidate, stream=True, timeout=180, allow_redirects=True, headers=headers) as r:
                    r.raise_for_status()
                    total = int(r.headers.get("Content-Length", 0))
                    descargado = 0
                    with open(ruta, "wb") as f:
                        for chunk in r.iter_content(chunk_size=1024 * 1024):
                            if not chunk:
                                continue
                            f.write(chunk)
                            descargado += len(chunk)
                            if total > 0:
                                pct = descargado * 100 // total
                                sys.stderr.write(
                                    f"\r   → {nombre} | {descargado/1e6:.2f} MB / {total/1e6:.2f} MB ({pct}%)"
                                )
                                sys.stderr.flush()
                sys.stderr.write("\n")
                log_info(f"Guardado en: {ruta}")
                return ruta
            except Exception as e:
                last_err = e
                log_warn(f"Intento fallido con {candidate}: {e}")
        if last_err:
            raise last_err

def descargar_plabacom(url: str, carpeta: Path = Path("Datos")) -> Path | None:
    """Compat: wrapper sobre _requests_download; si falla, marca en ARCHIVOS_NO_ENCONTRADOS."""
    try:
        return _requests_download(url, carpeta)
    except Exception as e:
        log_error(f"No se pudo descargar {url}: {e}")
        ARCHIVOS_NO_ENCONTRADOS.append(url)
        return None


# ======================================================
# CLI
# ======================================================
def main():
    import argparse
    p = argparse.ArgumentParser(description="Descargador PLABACOM/Coordinador (KISS)")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_te = sub.add_parser("te", help="Transferencias económicas (mes)")
    p_te.add_argument("--anio", type=int, required=True)
    p_te.add_argument("--mes", type=int, required=True)
    p_te.add_argument("--carpeta", type=Path, default=Path("data/te"))

    args = p.parse_args()

    if args.cmd == "te":
        descargar_lote_plabacom(args.anio, args.mes, args.carpeta)

if __name__ == "__main__":
    main()