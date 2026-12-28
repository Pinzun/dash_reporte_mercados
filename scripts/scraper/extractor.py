#!/usr/bin/env python3
"""
extractor.py — Extrae de los ZIPs del CEN solo los archivos que usa el dashboard
y los deja en data/raw/<fuente>/.

Dos modos:
  - Remoto (preferido): lee el ZIP directamente en PLABACOM con peticiones HTTP
    parciales (Range). Solo baja el índice del ZIP y el archivo buscado
    (ej. 64 MB en vez de un ZIP de 2,5 GB).
  - Local (respaldo): si el servidor no acepta Range, se descarga el ZIP completo
    a data/descargados/ y se extrae desde ahí.

Si el archivo buscado viene dentro de otro ZIP (ej. cmg2607_15min_formateado.zip),
se extrae también el contenido.

Uso CLI (desde la carpeta del proyecto):
  python -m scripts.scraper.extractor                      # todos los ZIPs de data/descargados
  python -m scripts.scraper.extractor --zip ruta/al.zip
"""
from __future__ import annotations

import io
import re
import shutil
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path

import requests

from scripts.comun import DESCARGADOS_DIR, raw_dir
from scripts.scraper.utils import BROWSER_HEADERS, log_error, log_info, log_warn


# ── Reglas de extracción ──────────────────────────────────────────────────────
@dataclass(frozen=True)
class Regla:
    zip: re.Pattern       # nombre del ZIP del CEN
    miembro: re.Pattern   # nombre (sin carpeta) del archivo a extraer
    destino: str          # fuente → data/raw/<destino>/


REGLAS: list[Regla] = [
    # CMg 15 minutos. Algunos meses viene comprimido dentro del ZIP (ej. 2607).
    Regla(re.compile(r"03\s*Bases\s*de\s*Datos", re.I),
          re.compile(r"^cmg\d{4}_15min_formateado.*\.(csv|zip)$", re.I), "cmg"),
    # Cuadro de pago de potencia mensual (carpeta "06. Cuadro de pago")
    Regla(re.compile(r"Balance_Psuf", re.I),
          re.compile(r"^BPre Cuadro de Pago_.*\.xlsm$", re.I), "cp_potencia"),
    # Potencia de suficiencia por central (carpeta "2.1. Potencia de suficiencia"):
    # InformeSUF hasta 2509, PSuficiencia desde 2510
    Regla(re.compile(r"Balance_Psuf", re.I),
          re.compile(r"^(InformeSUF|PSuficiencia_).*\.xlsx$", re.I), "psuf"),
    # Cuadro de pagos SSCC
    Regla(re.compile(r"Balance_SSCC", re.I),
          re.compile(r"^1_CUADROS_PAGO_SSCC_.*\.xlsm$", re.I), "sscc"),
]

PATRON_INTERNO_CSV = re.compile(r"\.csv$", re.I)


def reglas_para(nombre_zip: str) -> list[Regla]:
    return [r for r in REGLAS if r.zip.search(nombre_zip)]


# ── Lectura remota por rangos ─────────────────────────────────────────────────
class RangoNoSoportado(Exception):
    """El servidor no responde 206 a una petición Range."""


class ArchivoRemoto(io.RawIOBase):
    """Archivo de solo lectura sobre HTTP Range, con caché de bloques."""

    def __init__(self, url: str, session: requests.Session | None = None,
                 bloque: int = 8 * 1024 * 1024, timeout: int = 120):
        super().__init__()
        self.url, self.bloque, self.timeout = url, bloque, timeout
        self.s = session or requests.Session()
        self.s.headers.update(BROWSER_HEADERS)
        r = self.s.get(url, headers={"Range": "bytes=0-0"}, timeout=30, stream=True)
        r.close()
        if r.status_code != 206 or "Content-Range" not in r.headers:
            raise RangoNoSoportado(f"status={r.status_code}")
        self.tamano = int(r.headers["Content-Range"].split("/")[-1])
        self.pos = 0
        self._cache: dict[int, bytes] = {}

    def readable(self) -> bool: return True
    def seekable(self) -> bool: return True
    def tell(self) -> int: return self.pos

    def seek(self, offset: int, whence: int = 0) -> int:
        base = {0: 0, 1: self.pos, 2: self.tamano}[whence]
        self.pos = max(0, base + offset)
        return self.pos

    def _bloque(self, n: int) -> bytes:
        if n not in self._cache:
            ini = n * self.bloque
            fin = min(ini + self.bloque, self.tamano) - 1
            for intento in range(3):
                try:
                    r = self.s.get(self.url, headers={"Range": f"bytes={ini}-{fin}"}, timeout=self.timeout)
                    if r.status_code != 206:
                        raise RangoNoSoportado(f"status={r.status_code}")
                    break
                except requests.RequestException:
                    if intento == 2:
                        raise
            if len(self._cache) > 4:          # memoria acotada (~40 MB)
                self._cache.pop(next(iter(self._cache)))
            self._cache[n] = r.content
        return self._cache[n]

    def readinto(self, b) -> int:
        if self.pos >= self.tamano:
            return 0
        n, off = divmod(self.pos, self.bloque)
        datos = self._bloque(n)[off:off + len(b)]
        b[:len(datos)] = datos
        self.pos += len(datos)
        return len(datos)


# ── Extracción ────────────────────────────────────────────────────────────────
def _guardar(origen, destino: Path) -> None:
    """Copia a un temporal y renombra, para no dejar archivos a medias."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_name(destino.name + ".part")
    with open(tmp, "wb") as dst:
        shutil.copyfileobj(origen, dst, length=1024 * 1024)
    tmp.replace(destino)


def _extraer_anidado(ruta_zip: Path, carpeta: Path) -> list[Path]:
    """Extrae los CSV de un ZIP que venía dentro de otro, y borra el ZIP interno."""
    salidas = []
    with zipfile.ZipFile(ruta_zip) as zi:
        for info in zi.infolist():
            nombre = Path(info.filename).name
            if nombre and PATRON_INTERNO_CSV.search(nombre):
                destino = carpeta / nombre
                with zi.open(info) as src:
                    _guardar(src, destino)
                log_info(f"  ↳ extraído de {ruta_zip.name}: {nombre}")
                salidas.append(destino)
    if not salidas:
        log_warn(f"{ruta_zip.name} no contiene CSV; se deja tal cual.")
        return [ruta_zip]
    ruta_zip.unlink()
    return salidas


def extraer_de_zipfile(zf: zipfile.ZipFile, nombre_zip: str, base: Path | None = None,
                       destinos: tuple[str, ...] | None = None) -> list[Path]:
    """
    Aplica las reglas a un ZIP abierto (local o remoto). Reemplaza si ya existe.
    `destinos` limita la extracción a esas fuentes (default: todas).
    """
    salidas: list[Path] = []
    for regla in reglas_para(nombre_zip):
        if destinos and regla.destino not in destinos:
            continue
        carpeta = raw_dir(regla.destino, base)
        encontrados = [i for i in zf.infolist()
                       if Path(i.filename).name and not Path(i.filename).name.startswith("~$")
                       and regla.miembro.search(Path(i.filename).name)]
        if not encontrados:
            log_warn(f"{nombre_zip}: no contiene archivos '{regla.miembro.pattern}'.")
            continue
        for info in encontrados:
            nombre = Path(info.filename).name
            destino = carpeta / nombre
            log_info(f"Extrayendo {nombre} ({info.compress_size / 1e6:.0f} MB comprimido) → raw/{regla.destino}/")
            with zf.open(info) as src:
                _guardar(src, destino)
            if destino.suffix.lower() == ".zip":
                salidas += _extraer_anidado(destino, carpeta)
            else:
                salidas.append(destino)
    return salidas


def extraer_zip(zip_path: Path, base: Path | None = None,
                destinos: tuple[str, ...] | None = None) -> list[Path]:
    """Extrae desde un ZIP local."""
    try:
        with zipfile.ZipFile(zip_path) as zf:
            return extraer_de_zipfile(zf, zip_path.name, base, destinos)
    except zipfile.BadZipFile:
        log_error(f"ZIP corrupto o inválido: {zip_path.name}")
        return []


def extraer_desde_url(url: str, base: Path | None = None,
                      carpeta_descarga: Path | None = None,
                      destinos: tuple[str, ...] | None = None) -> list[Path]:
    """
    Extrae los archivos del ZIP en `url` sin descargarlo completo.
    Si el servidor no acepta Range, descarga el ZIP a data/descargados/ y extrae localmente.
    """
    from urllib.parse import unquote
    from scripts.scraper.utils import _requests_download

    nombre_zip = unquote(url.rsplit("/", 1)[-1])
    try:
        remoto = ArchivoRemoto(url)
        log_info(f"Leyendo índice de {nombre_zip} ({remoto.tamano / 1e6:,.0f} MB) sin descargarlo completo…")
        with zipfile.ZipFile(io.BufferedReader(remoto, buffer_size=1024 * 1024)) as zf:
            return extraer_de_zipfile(zf, nombre_zip, base, destinos)
    except RangoNoSoportado as e:
        log_warn(f"El servidor no acepta descarga parcial ({e}); se descarga el ZIP completo.")
    carpeta = carpeta_descarga or ((base / "descargados") if base else DESCARGADOS_DIR)
    ruta = _requests_download(url, carpeta)
    return extraer_zip(ruta, base, destinos) if ruta else []


def extraer_todos(carpeta: Path | None = None, base: Path | None = None) -> list[Path]:
    """Procesa todos los ZIPs locales de data/descargados/ (y sus subcarpetas)."""
    carpeta = carpeta or DESCARGADOS_DIR
    zips = sorted(carpeta.rglob("*.zip")) if carpeta.exists() else []
    if not zips:
        log_info(f"No hay ZIPs locales en {carpeta}.")
        return []
    salidas = []
    for z in zips:
        log_info(f"→ {z.name}")
        salidas += extraer_zip(z, base)
    log_info(f"Extracción completada: {len(salidas)} archivo(s).")
    return salidas


def main() -> int:
    import argparse
    p = argparse.ArgumentParser(description="Extractor de ZIPs — Dashboard Mercados")
    p.add_argument("--zip", type=Path, default=None, help="ZIP específico (default: todos en data/descargados)")
    args = p.parse_args()
    if args.zip:
        if not args.zip.exists():
            log_error(f"No existe: {args.zip}")
            return 1
        extraer_zip(args.zip)
    else:
        extraer_todos()
    return 0


if __name__ == "__main__":
    sys.exit(main())
