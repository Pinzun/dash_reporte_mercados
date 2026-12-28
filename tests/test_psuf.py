"""P01–P14: potencia de suficiencia — formatos, historial, valor vigente y control V16."""
from datetime import date
from pathlib import Path

import pandas as pd
import pytest

from conftest import escribir_informe_suf, escribir_psuficiencia, insumos_completos
from scripts.comun import escribir_csv, leer_csv
from scripts.prepara_psuf import (Calculo, categoria_tecnologia, identificar, leer_historial,
                                  nombre_central, preparar_psuf)

FV = "Parques Fotovoltaicos"


def mes(aamm: int) -> pd.Timestamp:
    return pd.Timestamp(2000 + aamm // 100, aamm % 100, 1)


def mensual(data, aamm, filas, version="v2.0", **kw):
    return escribir_psuficiencia(data / f"raw/psuf/PSuficiencia_Pre{aamm}_{version}.xlsx", filas, mes(aamm), **kw)


def vigente(data, anio=2026):
    return leer_csv(data / f"final/psuf/psuf_{anio}.csv")


def historial(data, anio=2026):
    return leer_historial(data / f"final/psuf_historial/psuf_historial_{anio}.csv")


def a(mw, unidad="PFV A", id_="00001-00000-C", empresa="E1"):
    return (id_, empresa, unidad, FV, 1, mw)


@pytest.mark.parametrize("nombre,esperado", [
    ("InformeSUF25_PRO_2509_v2.xlsx", Calculo(2025, "mensual", 202509, "2.0")),
    ("InformeSUF25-PRO-2509-v3.xlsx", Calculo(2025, "mensual", 202509, "3.0")),
    ("InformeSUF26_PRO_2604_v2_2.xlsx", Calculo(2026, "mensual", 202604, "2.0")),
    ("InformeSUF24_DEF_v1.xlsx", Calculo(2024, "reliquidacion", 202412, "1.0")),
    ("PSuficiencia_Pre2604_v2.1.xlsx", Calculo(2026, "mensual", 202604, "2.1")),
    ("PSuficiencia_Pre2512_v2.xlsx", Calculo(2025, "mensual", 202512, "2.0")),
    ("InformeSUF26_PRO.xlsx", None), ("PSuficiencia_Pre2613_v1.xlsx", None), ("InformeSUF_final.xlsx", None)])
def test_P01_identifica_por_nombre(nombre, esperado):
    assert identificar(Path(nombre)) == esperado


@pytest.mark.parametrize("unidad,central", [
    ("HE RALCO U1", "HE RALCO"), ("TER TOCOPILLA U16-TG-TV", "TER TOCOPILLA"), ("TER ATACAMA CC1-TG1", "TER ATACAMA"),
    ("TER OLIVOS (U61-U72)", "TER OLIVOS"), ("BESS ALFALFAL VR2", "BESS ALFALFAL"),
    ("HP QUELTEHUES U3 [NO_MOSTRAR]", "HP QUELTEHUES"),
    ("HP LA CONFIANZA U1 [EN_REVISION]", "HP LA CONFIANZA"), ("BESS ANDES SOLAR IV", "BESS ANDES SOLAR IV")])
def test_P02_nombre_de_central(unidad, central):
    assert nombre_central(unidad) == central


@pytest.mark.parametrize("tec,unidad,esperada", [
    (FV, "PFV A", "Solares"), (FV, "PMGD PFV A", "PMGD Solares"), (FV, "PMG PFV A", "PMGD Solares"),
    ("Turbina Vapor - Carbón", "GEO CERRO PABELLON U1", "Geotérmica"),
    ("Turbina Vapor - Carbón", "TER ANGAMOS U1", "Termoeléctricas"),
    ("BESS", "PMGD PFV A", "BESS"), ("PMGD Solares", "PMGD PFV A", "PMGD Solares")])
def test_P03_categoria_de_tecnologia(tec, unidad, esperada):
    assert categoria_tecnologia(tec, unidad) == esperada


@pytest.mark.parametrize("hoja,columnas", [("Resultados", ("Psuf_pre [MW]", "Psuf_def [MW]")),
                                           ("Resultados", ("psuf_pre", "psuf_def")),
                                           ("Factores", ("Psuf_pre [MW]", "Psuf_def [MW]"))])
def test_P04_formatos_del_cen_desde_2510(data, hoja, columnas):
    mensual(data, 2601, [a(10.0)], hoja=hoja, columnas_psuf=columnas)
    preparar_psuf(data)
    assert vigente(data)["psuf_mw"].tolist() == [10.0]
    assert historial(data)["psuf_pre_mw"].tolist() == [18.0]


def test_P05_hasta_2025_cada_mensual_reemplaza_al_anterior(data):
    escribir_informe_suf(data / "raw/psuf/InformeSUF25_PRO_2509_v2.xlsx", [("C1", "E1", "Solar", 1, 5.0)])
    mensual(data, 2510, [a(9.0)], anual=True)
    preparar_psuf(data)
    v = vigente(data, 2025)
    assert v["psuf_mw"].tolist() == [9.0] and v["estado"].tolist() == ["pre"]
    h = historial(data, 2025)
    assert dict(zip(h["periodo"], h["en_uso"])) == {202509: 0, 202510: 1}      # el anterior no se pierde


def test_P06_desde_2026_acumula_ponderado_por_horas(data):
    mensual(data, 2601, [a(10.0)])
    mensual(data, 2602, [a(20.0, empresa="E2"), a(31.0, "PFV B", "00002-00000-C")])
    preparar_psuf(data)
    v = vigente(data).set_index("central")
    assert v.loc["PFV A", "psuf_mw"] == pytest.approx((10 * 744 + 20 * 672) / 1416)
    assert v.loc["PFV B", "psuf_mw"] == pytest.approx(31 * 672 / 1416)         # 0 MW en enero
    assert v.loc["PFV A", "empresa"] == "E2" and set(v["estado"]) == {"acumulado"}


def test_P07_version_nueva_reemplaza_y_orden_de_carga_no_importa(data):
    mensual(data, 2602, [a(20.0)])
    preparar_psuf(data)
    mensual(data, 2601, [a(10.0)], version="v2.0")
    preparar_psuf(data)
    mensual(data, 2601, [a(99.0)], version="v1.0")                              # versión vieja que llega tarde
    preparar_psuf(data)
    assert vigente(data)["psuf_mw"].iloc[0] == pytest.approx((10 * 744 + 20 * 672) / 1416)
    assert len(historial(data)) == 3 and historial(data)["en_uso"].sum() == 2


def test_P08_reliquidaciones_reemplazan_y_quedan_en_historial(data):
    mensual(data, 2601, [a(10.0)])
    escribir_informe_suf(data / "raw/psuf/InformeSUF26_DEF_v1.xlsx", [("C1", "E1", "Solar", 1, 7.0)])
    preparar_psuf(data)
    escribir_informe_suf(data / "raw/psuf/InformeSUF26_DEF_v2.xlsx", [("C1", "E1", "Solar", 1, 8.0)])
    preparar_psuf(data)
    mensual(data, 2602, [a(50.0)])                                              # un mensual posterior no la pisa
    preparar_psuf(data)
    assert vigente(data)["psuf_mw"].tolist() == [8.0] and vigente(data)["estado"].tolist() == ["def"]
    assert historial(data)["psuf_mw"].sum() == 10.0 + 7.0 + 8.0 + 50.0


def test_P09_agrupa_unidades_sin_mezclar_centrales(data):
    mensual(data, 2601, [
        ("00127-00043-U", "ENEL", "HE RALCO U1", "Hidráulica Embalse", 1, 100.0),
        ("00127-00044-U", "ENEL", "HE RALCO U2", "Hidráulica Embalse", 1, 50.0),
        ("92333-90016-U", "X", "BESS ANDES SOLAR II-B", "BESS", 1, 3.0),
        ("92333-90029-U", "Y", "BESS ANDES SOLAR IV", "BESS", 1, 4.0),
        ("02371-05615-U", "Z", "PMGD PFV FRAGATA", FV, 1, 1.0),
        ("02371-90001-U", "Z", "PMGD PFV FRAGATA", "BESS", 1, 2.0),
        ("02089-00000-C", "W", "PMGD PFV BLU", FV, 1, 0.5),                      # ID repetido en el origen
        ("02089-00000-C", "W", "PMGD PFV CAUCE SOLAR", FV, 1, 1.5)])
    preparar_psuf(data)
    v = vigente(data)
    assert v.loc[v["central"] == "HE RALCO", "psuf_mw"].tolist() == [150.0]
    assert len(v) == 7 and v["psuf_mw"].sum() == 162.0


def test_P10_filas_invalidas_se_omiten_con_aviso(data, capsys):
    escribir_informe_suf(data / "raw/psuf/InformeSUF25_PRO_2509_v2.xlsx", [
        ("C1", "E1", "Solar", 1, 5.0), ("C2", "E1", "Solar", 1, "FALSO"), (None, None, None, None, 5.0),
        ("C3", "E1", "Biogás", "2", 1.0)])
    (data / "raw/psuf/InformeSUF_raro.xlsx").write_bytes(b"x")
    mensual(data, 2601, [a(10.0)], demanda=50.0)
    preparar_psuf(data)
    out = capsys.readouterr().out
    assert vigente(data, 2025)["central"].tolist() == ["C1", "C3"]
    assert "posible total" in out and "['C2']" in out and "Biogás" in out
    assert "la demanda del informe es 50.0" in out
    assert (data / "raw/psuf/InformeSUF_raro.xlsx").exists()                    # no se mueve ni detiene el proceso


def test_P11_periodo_distinto_al_nombre_es_error(data):
    escribir_psuficiencia(data / "raw/psuf/PSuficiencia_Pre2602_v2.xlsx", [a(1.0)], mes(2601))
    with pytest.raises(ValueError, match="202602"):
        preparar_psuf(data)


def test_P12_no_toca_anios_sin_informes_nuevos(data, capsys):
    """2024 y 2025 cargados antes de existir el historial."""
    for anio, estado in ((2024, "def"), (2025, "pre")):
        previo = pd.DataFrame([[anio, "TER A U1", "E1", "Solar", "Solar", 1, 3.0, estado, "x.xlsx"]],
                              columns=vigente_columnas())
        escribir_csv(previo, data / f"final/psuf/psuf_{anio}.csv")
    escribir_informe_suf(data / "raw/psuf/procesados/InformeSUF25_PRO_2512_v1.xlsx", [("C1", "E1", "Solar", 1, 7.0)])
    escribir_informe_suf(data / "raw/psuf/procesados/InformeSUF26_PRO_2601_v2.xlsx", [("C1", "E1", "Solar", 1, 7.0)])
    antes = (data / "final/psuf/psuf_2025.csv").read_bytes()
    assert preparar_psuf(data) == []
    mensual(data, 2602, [a(10.0)])
    preparar_psuf(data)
    assert (data / "final/psuf/psuf_2025.csv").read_bytes() == antes            # año cerrado intacto
    assert sorted(historial(data)["periodo"]) == [202601, 202602]               # 2026 recupera procesados/
    escribir_informe_suf(data / "raw/psuf/InformeSUF24_PRO_2411_v1.xlsx", [("C1", "E1", "Solar", 1, 99.0)])
    preparar_psuf(data)
    assert vigente(data, 2024)["psuf_mw"].tolist() == [3.0]                     # definitivo previo protegido
    assert "se conserva el valor definitivo" in capsys.readouterr().out


def vigente_columnas():
    from scripts.prepara_psuf import COLUMNAS
    return COLUMNAS


def test_P14_no_mezcla_formatos_ni_falla_por_informes_antiguos(data, capsys):
    """Caso real: InformeSUF26 v2_2 en procesados/, uno con las columnas corridas."""
    import main
    insumos_completos(data)
    viejos = data / "raw/psuf/procesados"
    escribir_informe_suf(viejos / "InformeSUF26_PRO_2601_v2_2.xlsx", [("C1", "E1", "Solar", 1, 99.0)])
    escribir_informe_suf(viejos / "InformeSUF26_PRO_2602_v2_2.xlsx", [("E1", "Solar", "1", 5.0, "00001-00000-C")])
    escribir_informe_suf(viejos / "InformeSUF26_PRO_2603_v2_2.xlsx", [("E1", "Solar", "1", 5.0, "00001-00000-C")])
    for aamm, version in ((2601, "v1"), (2602, "v2.1")):
        mensual(data, aamm, [a(10.0)], version=version)
    assert main.main(["--solo-procesar"], data_dir=data) == 0
    out = capsys.readouterr().out
    assert "InformeSUF26_PRO_2603_v2_2.xlsx (de procesados/) no se pudo leer" in out
    assert vigente(data)["central"].tolist() == ["PFV A"] and vigente(data)["psuf_mw"].tolist() == [10.0]
    escribir_informe_suf(data / "raw/psuf/InformeSUF26_PRO_2601_v3.xlsx", [("C1", "E1", "Solar", 1, 99.0)])
    preparar_psuf(data)                                                         # tampoco si llega después
    assert vigente(data)["psuf_mw"].tolist() == [10.0]


def test_P13_V16_vigente_e_historial(data, capsys):
    from scripts.prepara_cmg import preparar_cmg
    from scripts.prepara_cp_potencia import preparar_cp_potencia
    from scripts.prepara_nivel_contratacion import preparar_nivel_contratacion
    from scripts.prepara_sscc import preparar_sscc
    from scripts.validar_salidas import validar_salidas
    insumos_completos(data)
    mensual(data, 2601, [a(10.0)], version="v1")
    mensual(data, 2603, [a(20.0)])
    for fn in (preparar_cmg, preparar_cp_potencia, preparar_psuf, preparar_sscc, preparar_nivel_contratacion):
        fn(data)
    hoy = date(2026, 6, 1)
    assert validar_salidas(data, hoy=hoy)
    out = capsys.readouterr().out
    assert "no incluye 2026-02" in out and "2026-01 usa la versión 1" in out
    ruta = data / "final/psuf/psuf_2026.csv"
    escribir_csv(leer_csv(ruta).assign(psuf_mw=1.0), ruta)
    assert not validar_salidas(data, hoy=hoy)
    assert "[ERROR] V16" in capsys.readouterr().out
