
from pathlib import Path
from utils import log_info, log_warn
import os
from utils import _normalize_coordinador_host
# ======================================================
# Selenium: sesión reutilizable para todo un bloque
# ======================================================
class _BrowserSession:
    def __init__(self, download_dir: Path, headless: bool = False, debug: bool = True):
        self.download_dir = download_dir.resolve()
        self.headless = headless
        self.debug = debug
        self.driver = None

    def __enter__(self):
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options as ChromeOptions

        self.download_dir.mkdir(parents=True, exist_ok=True)

        opts = ChromeOptions()
        opts.page_load_strategy = "eager"  # carga más rápida
        if self.headless:
            opts.add_argument("--headless=new")
        opts.add_argument("--disable-gpu")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--window-size=1366,768")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        if not self.headless:
            # visible por defecto; cerraremos en __exit__ salvo KEEP_CHROME_OPEN=1
            opts.add_experimental_option("detach", True)

        prefs = {
            "download.default_directory": str(self.download_dir),
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        }
        opts.add_experimental_option("prefs", prefs)

        self.driver = webdriver.Chrome(options=opts)

        # “Sembrar” cookies con reintentos
        try:
            ok = self._safe_get("https://www.coordinador.cl/")
            import time; time.sleep(1.0)
            if not ok:
                log_warn("No se pudo abrir la home tras reintentos (seguimos).")
        except Exception as e:
            log_warn(f"No se pudo abrir home coordinador.cl: {e}")

        return self

    def __exit__(self, exc_type, exc, tb):
        # Cerrar siempre al terminar, salvo que se pida mantenerlo
        keep_open = os.environ.get("KEEP_CHROME_OPEN", "0") == "1"
        if self.driver and not keep_open:
            try:
                self.driver.quit()
                log_info("Ventana de Chrome cerrada correctamente.")
            except Exception as e:
                log_warn(f"No se pudo cerrar Chrome: {e}")

    def _safe_get(self, url: str, max_tries: int = 4) -> bool:
        """driver.get con reintentos y normalización de host (maneja ERR_NAME_NOT_RESOLVED)."""
        import time
        from selenium.common.exceptions import WebDriverException

        url = _normalize_coordinador_host(url)

        def _backoff(i: int) -> float:
            return 0.5 * (i + 1)  # 0.5, 1.0, 1.5…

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

        # Ir a la carpeta del recurso (mejor referer)
        try:
            p = urlparse(url)
            dir_url = f"{p.scheme}://{p.netloc}/" + "/".join(p.path.split("/")[:-1]) + "/"
            ok = self._safe_get(dir_url)
            if not ok:
                log_warn(f"No se pudo abrir la carpeta {dir_url} (seguimos).")
            time.sleep(0.8)
        except Exception:
            pass

        # Abrir archivo con reintentos
        ok = self._safe_get(url)
        if not ok:
            log_warn(f"No se pudo abrir el archivo (GET) tras reintentos: {url}")
            return None

        # Esperar a que aparezca el archivo (zip/xlsx)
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
            candidates = [p for p in self.download_dir.glob("*.zip")] + \
                         [p for p in self.download_dir.glob("*.xlsx")]
            if candidates:
                elegido = max(candidates, key=lambda p: p.stat().st_mtime)

        return elegido
