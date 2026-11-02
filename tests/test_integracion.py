"""I01–I09: main.py completo sobre un data/ temporal (sin red)."""
import hashlib
import tempfile

import pandas as pd
import pytest

import main
from conftest import escribir_cmg_15min, escribir_sscc, filas_sscc_balanceadas, insumos_completos
from scripts.comun import FUENTES, leer_csv


def huella(data):
    return {p.relative_to(data).as_posix(): hashlib.md5(p.read_bytes()).hexdigest()
            for p in (data / "final").rglob("*") if p.is_file()}


def insumos_en_raw(data):
    return sorted(p.name for f in FUENTES for p in (data / "raw" / f).glob("*") if p.is_file())


@pytest.fixture
def temp_aislado(tmp_path, monkeypatch):
    """Los respaldos de main.py van a una carpeta temporal propia, para revisarla."""
    carpeta = tmp_path / "tmp"
    carpeta.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(carpeta))
    return carpeta


def correr(data, *args):
    return main.main(list(args) or ["--solo-procesar"], data_dir=data)


def test_I01_primera_ejecucion(data_con_insumos, temp_aislado, capsys):
    data = data_con_insumos
    assert correr(data) == 0, capsys.readouterr().out
    for f in FUENTES:
        assert list((data / "final" / f).glob("*_2025.csv")), f
    assert insumos_en_raw(data) == []                                  # todo pasó a procesados/
    assert (data / "raw/sscc/procesados/1_CUADROS_PAGO_SSCC_2501_def.xlsm").exists()
    assert (data / "final/_resumen_validacion.json").exists()
    assert list(temp_aislado.iterdir()) == []                          # respaldo borrado


def test_I02_mes_nuevo_conserva_los_anteriores(data_con_insumos):
    data = data_con_insumos
    assert correr(data) == 0
    antes = leer_csv(data / "final/cmg/cmg_horario_2025.csv")
    escribir_cmg_15min(data / "raw/cmg/cmg2503_15min_formateado.csv", 2025, 3, {"BARRA_A_220": 50.0, "BARRA_B_110": 60.0})
    escribir_sscc(data / "raw/sscc/1_CUADROS_PAGO_SSCC_2503_def.xlsm", pd.Timestamp(2025, 3, 1), filas_sscc_balanceadas(3))
    assert correr(data) == 0
    despues = leer_csv(data / "final/cmg/cmg_horario_2025.csv")
    assert sorted((despues["fecha_id"] // 100).unique()) == [202501, 202502, 202503]
    pd.testing.assert_frame_equal(despues[despues["fecha_id"] < 20250301].reset_index(drop=True), antes)
    assert sorted(leer_csv(data / "final/sscc/sscc_2025.csv")["fecha_id"].unique()) == [20250101, 20250201, 20250301]


def test_I03_sin_insumos_nuevos_no_cambia_nada(data_con_insumos):
    data = data_con_insumos
    assert correr(data) == 0
    antes = huella(data)
    assert correr(data) == 0
    assert huella(data) == antes


def test_I04_error_de_validacion_restaura_y_deja_insumos(data_con_insumos, temp_aislado, capsys):
    data = data_con_insumos
    assert correr(data) == 0
    antes = huella(data)
    escribir_cmg_15min(data / "raw/cmg/cmg3101_15min_formateado.csv", 2031, 1, {"B": 1.0})   # mes futuro
    assert correr(data) == 1
    out = capsys.readouterr().out
    assert "[ERROR] V04" in out and "restaurado" in out
    assert huella(data) == antes
    assert insumos_en_raw(data) == ["cmg3101_15min_formateado.csv"]
    assert list(temp_aislado.iterdir()) == []


def test_I05_error_de_proceso_restaura_y_deja_insumos(data_con_insumos):
    data = data_con_insumos
    assert correr(data) == 0
    antes = huella(data)
    escribir_cmg_15min(data / "raw/cmg/cmg2503_15min_formateado.csv", 2025, 3, {"B": 1.0})
    (data / "raw/cmg/roto.csv").write_text("a;b\n1;2\n")
    assert correr(data) == 1
    assert huella(data) == antes
    assert insumos_en_raw(data) == ["cmg2503_15min_formateado.csv", "roto.csv"]


def test_I06_libreria_faltante_se_detiene_al_inicio(data, monkeypatch, capsys):
    real = main.importlib.import_module

    def falso(nombre, *a, **k):
        if nombre == "openpyxl":
            raise ImportError(nombre)
        return real(nombre, *a, **k)

    monkeypatch.setattr(main.importlib, "import_module", falso)
    assert correr(data) == 1
    out = capsys.readouterr().out
    assert "Faltan librerías" in out and "pip install --user openpyxl==" in out


def test_I07_ctrl_c_restaura(data_con_insumos, monkeypatch, capsys):
    data = data_con_insumos
    assert correr(data) == 0
    antes = huella(data)
    escribir_cmg_15min(data / "raw/cmg/cmg2503_15min_formateado.csv", 2025, 3, {"B": 1.0})

    def interrumpir(*a, **k):
        raise KeyboardInterrupt

    import scripts.prepara_sscc
    monkeypatch.setattr(scripts.prepara_sscc, "preparar_sscc", interrumpir)
    assert correr(data) == 1
    assert "interrumpido" in capsys.readouterr().out
    assert huella(data) == antes
    assert insumos_en_raw(data) == ["cmg2503_15min_formateado.csv"]


def test_I08_descarga_simulada_y_limpieza(data, monkeypatch, capsys):
    from scripts.scraper import descargador as d
    monkeypatch.setattr(main, "DEPENDENCIAS_DESCARGA", {})

    def deja_insumos(anio, mes, base=None, **k):
        insumos_completos(base, anio, (mes,))
        (base / "descargados").mkdir(exist_ok=True)
        (base / "descargados" / "zip_completo.zip").write_bytes(b"x")
        return []

    def no_publicado(anio, mes, base=None, **k):
        d.ARCHIVOS_NO_ENCONTRADOS.append(f"Balance_SSCC {anio}-{mes:02d}")
        return []

    monkeypatch.setattr(d, "descargar_lote_plabacom", deja_insumos)
    monkeypatch.setattr(d, "descargar_suficiencia_potencia", lambda *a, **k: [])
    monkeypatch.setattr(d, "descargar_sscc", no_publicado)
    monkeypatch.setattr(d, "descargar_nivel_contratacion", lambda *a, **k: [])
    assert correr(data, "--anio", "2025", "--mes", "3") == 0
    out = capsys.readouterr().out
    assert "[AVISO] 1 recurso(s) no encontrado(s)" in out and "Balance_SSCC 2025-03" in out
    assert not (data / "descargados" / "zip_completo.zip").exists()
    assert (data / "final/cmg/cmg_horario_2025.csv").exists()


@pytest.mark.parametrize("args", [["--anio", "2025", "--mes", "13"], ["--anio", "2025"],
                                  ["--solo-descargar", "--solo-procesar"], ["--opcion-rara"]])
def test_I09_argumentos_invalidos(data, args):
    assert correr(data, *args) == 1
