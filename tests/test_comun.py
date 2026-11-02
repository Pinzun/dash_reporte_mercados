"""U01–U05: utilidades comunes (fechas, mezcla por mes, prioridad, decimales, insumos)."""
import pandas as pd
import pytest

from scripts.comun import (escribir_por_anio, fecha_id, leer_csv, listar_insumos,
                           mes_desde_aamm, mes_desde_abrev, mover_a_procesados)

COLS = ["fecha", "fecha_id", "clave", "valor", "estado"]


def _df(meses, valor=1.0, estado="pre", clave="X"):
    return pd.DataFrame({"fecha": [pd.Timestamp(2025, m, 1) for m in meses],
                         "clave": clave, "valor": valor, "estado": estado})


def test_U01_fechas():
    assert mes_desde_aamm("2606") == pd.Timestamp(2026, 6, 1)
    assert mes_desde_abrev("jun26") == pd.Timestamp(2026, 6, 1)
    assert mes_desde_abrev("DIC25") == pd.Timestamp(2025, 12, 1)
    assert fecha_id(pd.Series([pd.Timestamp(2025, 9, 7)])).iloc[0] == 20250907
    with pytest.raises(ValueError):
        mes_desde_aamm("2613")
    with pytest.raises(ValueError):
        mes_desde_abrev("xyz25")


def test_U02_mezcla_reemplaza_solo_los_meses_que_llegan(tmp_path):
    escribir_por_anio(_df([1, 2, 3], valor=1.0), tmp_path, "t", COLS, ["fecha_id"])
    escribir_por_anio(_df([2], valor=9.0), tmp_path, "t", COLS, ["fecha_id"])
    out = leer_csv(tmp_path / "t_2025.csv")
    assert out["valor"].tolist() == [1.0, 9.0, 1.0]
    assert out["fecha"].tolist() == ["2025-01-01", "2025-02-01", "2025-03-01"]
    assert out["fecha_id"].tolist() == [20250101, 20250201, 20250301]


def test_U02b_un_archivo_por_anio(tmp_path):
    df = pd.DataFrame({"fecha": [pd.Timestamp(2024, 12, 1), pd.Timestamp(2025, 1, 1)],
                       "clave": "X", "valor": 1.0, "estado": "pre"})
    escritas = escribir_por_anio(df, tmp_path, "t", COLS, ["fecha_id"])
    assert sorted(p.name for p in escritas) == ["t_2024.csv", "t_2025.csv"]


def test_U03_def_no_se_reemplaza_con_pre(tmp_path, capsys):
    prio = ("estado", {"pre": 0, "def": 1})
    escribir_por_anio(_df([1, 2], valor=5.0, estado="def"), tmp_path, "t", COLS, ["fecha_id"], prioridad=prio)
    escribir_por_anio(_df([2, 3], valor=1.0, estado="pre"), tmp_path, "t", COLS, ["fecha_id"], prioridad=prio)
    out = leer_csv(tmp_path / "t_2025.csv")
    assert out["estado"].tolist() == ["def", "def", "pre"]
    assert out["valor"].tolist() == [5.0, 5.0, 1.0]
    assert "se conservan los meses [202502]" in capsys.readouterr().out
    # y un 'def' sí reemplaza a un 'pre'
    escribir_por_anio(_df([3], valor=7.0, estado="def"), tmp_path, "t", COLS, ["fecha_id"], prioridad=prio)
    assert leer_csv(tmp_path / "t_2025.csv")["estado"].tolist() == ["def"] * 3


def test_U04_decimales_no_cambian_al_reescribir(tmp_path):
    valores = [0.1 + 0.2, 75.08927750000001, 1e-7, 123456789.123456789]
    df = pd.DataFrame({"fecha": pd.Timestamp(2025, 1, 1), "clave": list("abcd"), "valor": valores, "estado": "pre"})
    escribir_por_anio(df, tmp_path, "t", COLS, ["clave"])
    escribir_por_anio(_df([2]), tmp_path, "t", COLS, ["fecha_id", "clave"])   # reescribe el archivo
    out = leer_csv(tmp_path / "t_2025.csv")
    assert out.loc[out["fecha_id"] == 20250101, "valor"].tolist() == valores   # igualdad exacta


def test_U05_insumos_y_procesados(tmp_path):
    (tmp_path / "sub").mkdir()
    for n in ("a.csv", "~$a.csv", "sub/b.csv", "c.txt"):
        (tmp_path / n).write_text("x")
    archivos = listar_insumos(tmp_path, ("*.csv",))
    assert [p.name for p in archivos] == ["a.csv"]
    (tmp_path / "procesados").mkdir()
    (tmp_path / "procesados" / "a.csv").write_text("viejo")
    mover_a_procesados(archivos)
    assert not (tmp_path / "a.csv").exists()
    assert (tmp_path / "procesados" / "a.csv").read_text() == "x"
