
import requests
from urllib.parse import quote, unquote, urlparse
import os, sys
from pathlib import Path
# ======================================================
# Utilidades
# ======================================================

def _utf8_capable() -> bool:
    enc = (getattr(sys.stdout, "encoding", None) or "").lower()
    return "utf" in enc

def log_info(msg: str):
    prefix = "[✔ INFO]" if _utf8_capable() else "[INFO]"
    print(f"{prefix} {msg}")

def log_error(msg: str):
    prefix = "[✖ ERROR]" if _utf8_capable() else "[ERROR]"
    print(f"{prefix} {msg}")

def log_warn(msg: str):
    prefix = "[⚠ WARN]" if _utf8_capable() else "[WARN]"
    print(f"{prefix} {msg}")



MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}

BROWSER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    # Acepta ZIP y XLSX explícitamente
    "Accept": "application/zip,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream,*/*",
    "Accept-Language": "es-CL,es;q=0.9,en;q=0.8",
    "Connection": "keep-alive",
    "Referer": "https://www.coordinador.cl/",
}

def _carpeta_mes(mes: int | str) -> str:
    if isinstance(mes, str):
        mes = int(mes)
    return f"{mes:02d}_{MESES_ES[mes]}"

def _probe_ok(url: str, timeout: int = 12) -> bool:
    """Prueba existencia con GET parcial (solo si el server soporta Range). Útil para ZIP en S3/WordPress."""
    try:
        with requests.Session() as s:
            s.headers.update(BROWSER_HEADERS)
            r = s.get(url, headers={"Range": "bytes=0-0"}, timeout=timeout, stream=True)
            return r.status_code in (200, 206)
    except Exception:
        return False

def nombre_archivo_transferencias_economicas(prefijo: str, fecha: str, codigo: str = "BD01", ext: str = "zip"):
    return f"{prefijo}_{fecha}_{codigo}.{ext}"

def construye_plabacom_url(nombre_archivo: str, anio: int, mes: int | str,
                           categoria="Energia", estado="Definitivo", version="v_1",
                           base="https://cen-plabacom.s3.amazonaws.com") -> str:
    carpeta_mes = _carpeta_mes(mes)
    path = f"PLABACOM/{anio}/{carpeta_mes}/{categoria}/{estado}/{version}/{nombre_archivo}"
    return f"{base}/{quote(path, safe='/')}"

def _dir_referer(url: str) -> str:
    """Devuelve la carpeta del recurso como Referer."""
    try:
        p = urlparse(url)
        dir_path = "/".join(p.path.split("/")[:-1]) + "/"
        return f"{p.scheme}://{p.netloc}{dir_path}"
    except Exception:
        return "https://www.coordinador.cl/"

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

def _exists_simple_get(url: str, timeout: int = 12) -> bool:
    """Probar existencia sin Range (útil para .xlsx) con headers y referer."""
    try:
        with requests.Session() as s:
            s.headers.update(BROWSER_HEADERS)
            hdrs = {}
            if "coordinador.cl" in url:
                hdrs["Referer"] = _dir_referer(url)
                s.get("https://www.coordinador.cl/", timeout=8, allow_redirects=True)
            r = s.get(_normalize_coordinador_host(url), timeout=timeout, stream=True, allow_redirects=True, headers=hdrs)
            return r.status_code == 200
    except Exception:
        return False

def construye_vertimientos_url(anio: int, mes: int | str,
                               estado_sufijo="-PE-PFV_Publicar",
                               base="https://www.coordinador.cl/wp-content/uploads") -> str:
    if isinstance(mes, str): mes = int(mes)
    yy = f"{anio % 100:02d}"
    mm = f"{mes:02d}"
    nombre_mes = MESES_ES[mes]
    filename = f"Reducciones-de-Energia-Eolica-Solar-Hidro-en-el-SEN_{nombre_mes}-{yy}{estado_sufijo}.xlsx"
    path = f"{anio}/{mm}/{filename}"
    return f"{base}/{quote(path, safe='/')}"

def encontrar_mes_disponible_vert(anio: int, mes: int, max_retro: int = 12) -> tuple[int, int] | None:
    """¡Versión correcta!: usa GET normal (sin Range) para .xlsx."""
    for _ in range(max_retro):
        url = construye_vertimientos_url(anio, mes)
        if _exists_simple_get(url):
            return anio, mes
        anio, mes = ((anio - 1, 12) if mes == 1 else (anio, mes - 1))
    return None

def _coordinador_variants(url: str) -> list[str]:
    """No genera variantes; normaliza a www y retorna una sola opción (KISS)."""
    return [_normalize_coordinador_host(url)]


