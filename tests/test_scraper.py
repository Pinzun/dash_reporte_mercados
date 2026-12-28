"""U18–U24: extractor y descargador, sin red (servidor HTTP simulado)."""
import io
import os
import zipfile

import pytest

pytest.importorskip("requests")

from scripts.scraper import descargador, extractor  # noqa: E402
from scripts.scraper import utils  # noqa: E402


def _zip(contenido: dict[str, bytes], comprimir: bool = True) -> bytes:
    buf = io.BytesIO()
    modo = zipfile.ZIP_DEFLATED if comprimir else zipfile.ZIP_STORED
    with zipfile.ZipFile(buf, "w", modo) as z:
        for nombre, datos in contenido.items():
            z.writestr(nombre, datos)
    return buf.getvalue()


class _Respuesta:
    def __init__(self, status, content=b"", headers=None):
        self.status_code, self.content, self.headers = status, content, headers or {}

    def close(self):
        pass


class ServidorFalso:
    """Reemplaza requests.Session: entrega `datos` y registra los bytes pedidos."""

    def __init__(self, datos: bytes, acepta_rango: bool = True):
        self.datos, self.acepta_rango = datos, acepta_rango
        self.bytes_entregados = 0
        self.headers = {}

    def __call__(self):            # se usa como fábrica: requests.Session()
        return self

    def get(self, url, headers=None, timeout=None, stream=False, **kw):
        rango = (headers or {}).get("Range")
        if rango and self.acepta_rango:
            ini, fin = (int(x) for x in rango.split("=")[1].split("-"))
            trozo = self.datos[ini:fin + 1]
            self.bytes_entregados += len(trozo)
            return _Respuesta(206, trozo, {"Content-Range": f"bytes {ini}-{fin}/{len(self.datos)}"})
        self.bytes_entregados += len(self.datos)
        return _Respuesta(200, self.datos)


# ── Extractor ─────────────────────────────────────────────────────────────────
def test_U18_extraer_zip_local_aplica_reglas(tmp_path, data):
    ruta = tmp_path / "Balance_Psuf_2605_def.zip"
    ruta.write_bytes(_zip({
        "06. Cuadro de pago/BPre Cuadro de Pago_may26_v5_def.xlsm": b"cuadro",
        "06. Cuadro de pago/~$BPre Cuadro de Pago_may26_v5_def.xlsm": b"bloqueo",
        "05. Modelo Balance/Balance_2605_def.xlsm": b"otro",
    }))
    salidas = extractor.extraer_zip(ruta, data)
    assert [p.name for p in salidas] == ["BPre Cuadro de Pago_may26_v5_def.xlsm"]
    assert (data / "raw/cp_potencia/BPre Cuadro de Pago_may26_v5_def.xlsm").read_bytes() == b"cuadro"


def test_U18b_balance_psuf_trae_tambien_la_suficiencia(tmp_path, data):
    ruta = tmp_path / "Balance_Psuf_2611_def.zip"
    carpeta = "02. Flujo de potencia/2.1. Potencia de suficiencia/"
    ruta.write_bytes(_zip({
        carpeta + "PSuficiencia_Pre2611_v2.0.xlsx": b"psuf",
        carpeta + "Modificaciones_pro2611_v2.pdf": b"pdf",
        carpeta + "Estimacion_Demanda_Subsistemas_PSUF_PRO_202509_v2.xlsx": b"otro",
        "06. Cuadro de pago/BPre Cuadro de Pago_nov26_v5_def.xlsm": b"cuadro",
    }))
    assert [p.name for p in extractor.extraer_zip(ruta, data, destinos=("psuf",))] == ["PSuficiencia_Pre2611_v2.0.xlsx"]
    assert not list((data / "raw/cp_potencia").glob("*.xlsm"))
    assert len(extractor.extraer_zip(ruta, data)) == 2
    assert (data / "raw/psuf/PSuficiencia_Pre2611_v2.0.xlsx").read_bytes() == b"psuf"


def test_U19_zip_anidado_de_cmg(tmp_path, data):
    interno = _zip({"cmg2607_15min_formateado.csv": b"FECHA;HORA\n"})
    ruta = tmp_path / "03 Bases de Datos_2607_BD01.zip"
    ruta.write_bytes(_zip({"03 Bases de Datos_2607_BD01/01 Cmg/cmg2607_15min_formateado.zip": interno,
                           "03 Bases de Datos_2607_BD01/01 Cmg/Fpen_Reales_Consolidado.tsv": b"x"}))
    salidas = extractor.extraer_zip(ruta, data)
    assert [p.name for p in salidas] == ["cmg2607_15min_formateado.csv"]
    assert not (data / "raw/cmg/cmg2607_15min_formateado.zip").exists()   # el ZIP interno se borra


def test_U20_extraccion_remota_baja_solo_lo_necesario(monkeypatch, data):
    relleno = os.urandom(20 * 1024 * 1024)                       # 20 MB que no se deben bajar
    zip_bytes = _zip({"Respaldos/grande.xlsx": relleno,
                      "1_CUADROS_PAGO_SSCC_2608_def.xlsm": b"cuadro sscc"}, comprimir=False)
    servidor = ServidorFalso(zip_bytes)
    monkeypatch.setattr(extractor.requests, "Session", servidor)
    salidas = extractor.extraer_desde_url("https://x/PLABACOM/Balance_SSCC_2026_ago_def.zip", data)
    assert [p.name for p in salidas] == ["1_CUADROS_PAGO_SSCC_2608_def.xlsm"]
    assert salidas[0].read_bytes() == b"cuadro sscc"
    assert servidor.bytes_entregados < len(zip_bytes) / 2


def test_U21_sin_rango_descarga_completa_y_extrae(monkeypatch, data):
    zip_bytes = _zip({"1_CUADROS_PAGO_SSCC_2608_def.xlsm": b"cuadro"})
    monkeypatch.setattr(extractor.requests, "Session", ServidorFalso(zip_bytes, acepta_rango=False))
    descargas = []

    def descarga_falsa(url, carpeta):
        carpeta.mkdir(parents=True, exist_ok=True)
        destino = carpeta / "Balance_SSCC_2026_ago_def.zip"
        destino.write_bytes(zip_bytes)
        descargas.append(carpeta)
        return destino

    monkeypatch.setattr(utils, "_requests_download", descarga_falsa)
    salidas = extractor.extraer_desde_url("https://x/Balance_SSCC_2026_ago_def.zip", data)
    assert [p.name for p in salidas] == ["1_CUADROS_PAGO_SSCC_2608_def.xlsm"]
    assert descargas == [data / "descargados"]


# ── Descargador ───────────────────────────────────────────────────────────────
def test_U22_urls_plabacom():
    base = "https://cen-plabacom.s3.amazonaws.com/PLABACOM/2026/"
    assert descargador._psuf_url(2026, 6, 1, "Preliminar") == \
        base + "06_Junio/Potencia/Preliminar/v_1/Balance_Psuf_2606_pre.zip"
    assert descargador._psuf_url(2026, 5, 2, "Definitivo") == \
        base + "05_Mayo/Potencia/Definitivo/v_2/Balance_Psuf_2605_def.zip"
    assert descargador._sscc_url(2026, 8, 1) == \
        base + "08_Agosto/SSCC/Definitivo/v_1/Balance_SSCC_2026_ago_def.zip"
    te = utils.construye_plabacom_url(utils.nombre_archivo_transferencias_economicas("03 Bases de Datos", "2607"), 2026, 7)
    assert te == base + "07_Julio/Energia/Definitivo/v_1/03%20Bases%20de%20Datos_2607_BD01.zip"


@pytest.fixture
def descargador_sin_red(monkeypatch):
    probados, extraidos = [], []
    disponibles = set()

    def probe(url, timeout=12):
        probados.append(url)
        return url in disponibles

    monkeypatch.setattr(descargador, "_probe_ok", probe)
    monkeypatch.setattr(descargador, "extraer_desde_url", lambda url, base=None: extraidos.append(url) or [url])
    descargador.ARCHIVOS_NO_ENCONTRADOS.clear()
    yield disponibles, probados, extraidos
    descargador.ARCHIVOS_NO_ENCONTRADOS.clear()


def test_U23_potencia_prefiere_definitivo_y_version_mas_alta(descargador_sin_red):
    disponibles, probados, extraidos = descargador_sin_red
    pre_v2 = descargador._psuf_url(2026, 6, 2, "Preliminar")
    disponibles.add(pre_v2)
    descargador.descargar_suficiencia_potencia(2026, 6)
    assert "/Definitivo/v_5/" in probados[0] and "/Definitivo/v_1/" in probados[4]
    assert "/Preliminar/v_5/" in probados[5]
    assert extraidos == [pre_v2]
    disponibles.add(descargador._psuf_url(2026, 6, 1, "Definitivo"))
    extraidos.clear()
    descargador.descargar_suficiencia_potencia(2026, 6)
    assert "/Definitivo/v_1/" in extraidos[0]


def test_U24_no_usa_otro_mes_sin_avisar(descargador_sin_red):
    disponibles, probados, extraidos = descargador_sin_red
    disponibles.add(utils.construye_plabacom_url(
        utils.nombre_archivo_transferencias_economicas("03 Bases de Datos", "2606"), 2026, 6))
    assert descargador.descargar_lote_plabacom(2026, 7) == []          # 2607 no está: no usa 2606
    assert len(probados) == 1 and extraidos == []
    assert descargador.ARCHIVOS_NO_ENCONTRADOS == ["CMg (03 Bases de Datos) 2026-07"]
