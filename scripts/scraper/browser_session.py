#!/usr/bin/env python3
from __future__ import annotations

import os
from pathlib import Path

from scripts.scraper.utils import log_info, log_warn, _normalize_coordinador_host


# ======================================================
# Helpers: detección de browser instalado
# ======================================================

def _find_chrome_binary() -> str | None:
    """Busca Chrome en ubicaciones estándar de Windows."""
    candidates = [
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None


def _find_edge_binary() -> str | None:
    """Busca Microsoft Edge en ubicaciones estándar de Windows."""
    candidates = [
        os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
        os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None


# ======================================================
# Selenium: sesión reutilizable para todo un bloque
# ======================================================

class _BrowserSession:
    def __init__(self, download_dir: Path, headless: bool = False, debug: bool = True):
        self.download_dir = download_dir.resolve()
        self.headless = headless
        self.debug = debug
        self.driver = None
        self._browser_type = None  # "chrome" o "edge"

    def __enter__(self):
        import os

        # Workaround proxy SSL corporativo (MinEnergia)
        os.environ['WDM_SSL_VERIFY'] = '0'

        self.download_dir.mkdir(parents=True, exist_ok=True)

        prefs = {
            "download.default_directory": str(self.download_dir),
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        }

        chrome_bin = _find_chrome_binary()
        edge_bin = _find_edge_binary()

        if chrome_bin:
            log_info(f"Usando Chrome: {chrome_bin}")
            self._browser_type = "chrome"
            self.driver = self._init_chrome(chrome_bin, prefs)
        elif edge_bin:
            log_info(f"Chrome no encontrado. Usando Edge: {edge_bin}")
            self._browser_type = "edge"
            self.driver = self._init_edge(edge_bin, prefs)
        else:
            raise RuntimeError(
                "No se encontró Chrome ni Edge instalados. "
                "Instala Google Chrome en esta máquina."
            )

        try:
            self.driver.get("https://www.coordinador.cl/")
            import time; time.sleep(1.0)
        except Exception as e:
            log_warn(f"No se pudo abrir home coordinador.cl: {e}")

        return self

    def _init_chrome(self, binary_path: str, prefs: dict):
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options as ChromeOptions
        from selenium.webdriver.chrome.service import Service
        from webdriver_manager.chrome import ChromeDriverManager

        opts = ChromeOptions()
        opts.binary_location = binary_path
        opts.page_load_strategy = "eager"
        if self.headless:
            opts.add_argument("--headless=new")
        opts.add_argument("--disable-gpu")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--window-size=1366,768")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        if not self.headless:
            opts.add_experimental_option("detach", True)
        opts.add_experimental_option("prefs", prefs)

        service = Service(ChromeDriverManager().install())
        return webdriver.Chrome(service=service, options=opts)

    def _init_edge(self, binary_path: str, prefs: dict):
        from selenium import webdriver
        from selenium.webdriver.edge.options import Options as EdgeOptions
        from selenium.webdriver.edge.service import Service as EdgeService
        from webdriver_manager.microsoft import EdgeChromiumDriverManager

        opts = EdgeOptions()
        opts.binary_location = binary_path
        opts.page_load_strategy = "eager"
        if self.headless:
            opts.add_argument("--headless=new")
        opts.add_argument("--disable-gpu")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--window-size=1366,768")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        if not self.headless:
            opts.add_experimental_option("detach", True)
        opts.add_experimental_option("prefs", prefs)

        service = EdgeService(EdgeChromiumDriverManager().install())
        return webdriver.Edge(service=service, options=opts)

    def __exit__(self, exc_type, exc, tb):
        keep_open = os.environ.get("KEEP_CHROME_OPEN", "0") == "1"
        if self.driver and not keep_open:
            try:
                self.driver.quit()
                log_info("Ventana del browser cerrada correctamente.")
            except Exception as e:
                log_warn(f"No se pudo cerrar el browser: {e}")

    def _safe_get(self, url: str, max_tries: int = 4) -> bool:
        """driver.get con reintentos y normalización de host."""
        import time
        from selenium.common.exceptions import WebDriverException

        url = _normalize_coordinador_host(url)

        def _backoff(i: int) -> float:
            return 0.5 * (i + 1)

        for i in range(max_tries):
            try:
                self.driver.get(url)
                return True
            except WebDriverException as e:
                msg = str(e)
                wait = _backoff(i)
                if "ERR_NAME_NOT_RESOLVED" in msg or "net::ERR_NAME_NOT_RESOLVED" in msg:
                    log_warn(f"DNS no resolvió ({i+1}/{max_tries}). Reintento en {wait:.1f}s…")
                    time.sleep(wait)
                    continue
                log_warn(f"driver.get falló ({i+1}/{max_tries}): {e}. Reintento en {wait:.1f}s…")
                time.sleep(wait)
        return False

    def descargar(self, url: str) -> Path | None:
        """Descarga 1 URL usando la misma ventana. Devuelve la ruta del .zip/.xlsx si aparece."""
        from urllib.parse import urlparse
        import time

        try:
            p = urlparse(url)
            dir_url = f"{p.scheme}://{p.netloc}/" + "/".join(p.path.split("/")[:-1]) + "/"
            ok = self._safe_get(dir_url)
            if not ok:
                log_warn(f"No se pudo abrir la carpeta {dir_url} (seguimos).")
            time.sleep(0.8)
        except Exception:
            pass

        ok = self._safe_get(url)
        if not ok:
            log_warn(f"No se pudo abrir el archivo (GET) tras reintentos: {url}")
            return None

        inicio = time.time()
        timeout = 240
        elegido: Path | None = None

        while time.time() - inicio < timeout:
            time.sleep(1.0)
            files = list(self.download_dir.glob("*"))
            finalizados = [p for p in files if p.suffix.lower() in (".zip", ".xlsx")]
            if finalizados:
                elegido = max(finalizados, key=lambda p: p.stat().st_mtime)
                break

        if not elegido:
            candidates = (
                list(self.download_dir.glob("*.zip")) +
                list(self.download_dir.glob("*.xlsx"))
            )
            if candidates:
                elegido = max(candidates, key=lambda p: p.stat().st_mtime)

        return elegido