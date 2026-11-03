"""U06–U17: lectores de insumos (CMg, potencia, SSCC, nivel de contratación, suficiencia)."""
import pandas as pd
import pytest

from conftest import (escribir_cmg_15min, escribir_cuadro_anual, escribir_cuadro_mensual,
                      escribir_informe_suf, escribir_nivel_contratacion, escribir_sscc,
                      filas_sscc_balanceadas)
from scripts.comun import leer_csv
from scripts.prepara_cmg import leer_cmg, preparar_cmg
from scripts.prepara_cp_potencia import leer_cuadro, preparar_cp_potencia
from scripts.prepara_nivel_contratacion import preparar_nivel_contratacion
from scripts.prepara_psuf import clave_informe, preparar_psuf
from scripts.prepara_sscc import estado_desde_nombre, leer_sscc, preparar_sscc


# ── CMg ───────────────────────────────────────────────────────────────────────
def test_U06_cmg_promedio_horario_de_cuartos(tmp_path):
    ruta = escribir_cmg_15min(tmp_path / "cmg2501_15min_formateado.csv", 2025, 1, {"B1": 10.0, "B2": 20.0})
    df = leer_cmg(ruta)
    assert len(df) == 31 * 24 * 2
    assert set(df["cmg_usd_mwh"]) == {11.5, 21.5}          # base + promedio(0,1,2,3)
    assert df["hora"].min() == 1 and df["hora"].max() == 24
    assert df["fecha"].min() == pd.Timestamp(2025, 1, 1)


@pytest.mark.parametrize("formato", ["2408", "2412", "2508"])
def test_U07_cmg_formatos_historicos_del_cen(tmp_path, formato):
    ruta = escribir_cmg_15min(tmp_path / "x.csv", 2024, 8, {"A.BLANCAS_____013": 40.0}, formato=formato)
    df = leer_cmg(ruta)
    assert df["barra"].unique().tolist() == ["A.BLANCAS_____013"]
    assert (df["cmg_usd_mwh"] == 41.5).all()


def test_U07b_cmg_historico_ya_promediado_con_cmgr(tmp_path):
    ruta = tmp_path / "CMgBarras_2407_promedio.csv"
    ruta.write_text("FECHA,HORA,BARRA,CMgR[USD/MWh]\n20240701,1,B1,47.94704\n20240701,2,B1,48.0\n")
    df = leer_cmg(ruta)
    assert df["cmg_usd_mwh"].tolist() == [47.94704, 48.0]


def test_U08_cmg_sin_columnas_da_error_y_preparar_mueve_insumos(data):
    (data / "raw/cmg/roto.csv").write_text("a;b\n1;2\n")
    with pytest.raises(ValueError, match="faltan columnas"):
        preparar_cmg(data)
    (data / "raw/cmg/roto.csv").unlink()
    escribir_cmg_15min(data / "raw/cmg/cmg2501_15min_formateado.csv", 2025, 1, {"B1": 1.0})
    assert len(preparar_cmg(data)) == 1
    assert (data / "raw/cmg/procesados/cmg2501_15min_formateado.csv").exists()
    out = leer_csv(data / "final/cmg/cmg_horario_2025.csv")
    assert list(out.columns) == ["fecha", "fecha_id", "hora", "barra", "cmg_usd_mwh"]


# ── Potencia ──────────────────────────────────────────────────────────────────
def test_U09_cuadro_mensual(tmp_path, capsys):
    ruta = escribir_cuadro_mensual(tmp_path / "BPre Cuadro de Pago_feb25_v5_pre.xlsm",
                                   pd.Timestamp(2025, 1, 1), {"E1": -10.0, "E2": 10.0})
    df = leer_cuadro(ruta)
    assert df["fecha"].unique().tolist() == [pd.Timestamp(2025, 1, 1)]     # manda la hoja
    assert "no coincide" in capsys.readouterr().out                      # y avisa
    assert df.set_index("empresa")["pago_pf_pre"].to_dict() == {"E1": -10.0, "E2": 10.0}
    assert df["pago_pf_def"].isna().all() and (df["estado"] == "pre").all()


def test_U10_cuadro_anual_reliquidacion(tmp_path):
    ruta = escribir_cuadro_anual(tmp_path / "CP_Potencia_25_def.xlsm", [
        (pd.Timestamp(2025, 1, 1), "E1", 100.0, 80.0), (pd.Timestamp(2025, 1, 1), "E2", -100.0, -80.0),
        (pd.Timestamp(2025, 2, 1), "E1", 50.0, 55.0), (pd.Timestamp(2025, 2, 1), "E2", -50.0, -55.0)])
    df = leer_cuadro(ruta)
    assert len(df) == 4 and (df["estado"] == "def").all()
    e1 = df[(df["empresa"] == "E1") & (df["fecha"] == pd.Timestamp(2025, 1, 1))].iloc[0]
    assert (e1["pago_pf_pre"], e1["pago_pf_def"], e1["reliquidacion"]) == (100.0, 80.0, -20.0)


def test_U11_potencia_prioridad_en_la_misma_corrida(data):
    mes = pd.Timestamp(2025, 1, 1)
    escribir_cuadro_mensual(data / "raw/cp_potencia/BPre Cuadro de Pago_ene25_v5_pre.xlsm", mes, {"E1": -1.0, "E2": 1.0})
    escribir_cuadro_mensual(data / "raw/cp_potencia/BPre Cuadro de Pago_ene25_v5_def.xlsm", mes, {"E1": -2.0, "E2": 2.0})
    preparar_cp_potencia(data)
    out = leer_csv(data / "final/cp_potencia/cp_potencia_2025.csv")
    assert out["pago_pf_pre"].tolist() == [-2.0, 2.0]                  # gana el mensual _def
    escribir_cuadro_anual(data / "raw/cp_potencia/CP_Potencia_25_def.xlsm",
                          [(mes, "E1", -2.0, -3.0), (mes, "E2", 2.0, 3.0)])
    escribir_cuadro_mensual(data / "raw/cp_potencia/BPre Cuadro de Pago_ene25_v6_def.xlsm", mes, {"E1": -9.0, "E2": 9.0})
    preparar_cp_potencia(data)
    out = leer_csv(data / "final/cp_potencia/cp_potencia_2025.csv")
    assert out["estado"].unique().tolist() == ["def"]                  # gana la reliquidación anual
    assert out["pago_pf_def"].tolist() == [-3.0, 3.0]


def test_U12_potencia_ignora_otros_excel(data):
    (data / "raw/cp_potencia/PSuficiencia_Pre2606_v2.0.xlsx").write_bytes(b"no es un cuadro")
    assert preparar_cp_potencia(data) == []
    assert (data / "raw/cp_potencia/PSuficiencia_Pre2606_v2.0.xlsx").exists()


# ── SSCC ──────────────────────────────────────────────────────────────────────
def test_U13_sscc_criterio_power_query(tmp_path):
    filas = filas_sscc_balanceadas() + [("CO", "EMPRESA_C", 0.0, -5.0)]   # PAGA con signo negativo en origen
    df = leer_sscc(escribir_sscc(tmp_path / "1_CUADROS_PAGO_SSCC_2501_def.xlsm", pd.Timestamp(2025, 1, 1), filas))
    assert set(df["procedimiento"]) == {"Paga", "Recibe", "Balance"}
    paga = df[df["procedimiento"] == "Paga"]
    assert (paga["valor_clp"] <= 0).all()                              # Paga = -|PAGA|
    assert paga.loc[paga["empresa"] == "EMPRESA_C", "valor_clp"].iloc[0] == -5.0
    assert len(df) == 5 * 3                                             # sin encabezados ni totales
    assert (df["fecha"] == pd.Timestamp(2025, 1, 1)).all() and (df["estado"] == "def").all()


@pytest.mark.parametrize("nombre,estado", [
    ("1_CUADROS_PAGO_SSCC_2410_R01D.xlsm", "def"), ("1_CUADROS_PAGO_SSCC_2408_Definitivo.xlsm", "def"),
    ("1_CUADROS_PAGO_SSCC_2102_Def.xlsm", "def"), ("1_CUADROS_PAGO_SSCC_2609_pre.xlsm", "pre")])
def test_U14_sscc_estado_por_nombre(nombre, estado):
    assert estado_desde_nombre(nombre) == estado


def test_U14b_sscc_def_gana_a_pre_del_mismo_mes(data):
    mes = pd.Timestamp(2022, 6, 1)
    escribir_sscc(data / "raw/sscc/1_CUADROS_PAGO_SSCC_2206_pre.xlsm", mes, filas_sscc_balanceadas(1))
    escribir_sscc(data / "raw/sscc/1_CUADROS_PAGO_SSCC_2206_def.xlsm", mes, filas_sscc_balanceadas(2))
    preparar_sscc(data)
    out = leer_csv(data / "final/sscc/sscc_2022.csv")
    assert out["estado"].unique().tolist() == ["def"]
    assert out.loc[out["procedimiento"] == "Recibe", "valor_clp"].sum() == 260.0   # sin duplicar el mes


# ── Nivel de contratación ─────────────────────────────────────────────────────
def test_U15_nivel_contratacion(data):
    escribir_nivel_contratacion(data / "raw/nivel_contratacion/Nivel-de-Contratacion-2501-v1.xlsx",
                                [(2501, "E1", 999.0, 1.0, 1.0)])
    escribir_nivel_contratacion(data / "raw/nivel_contratacion/Nivel-de-Contratacion-2502-v2.xlsx",
                                [(2501, "E1", -100.0, 30.0, 20.0), (2502, "E1", 100.0, 30.0, 20.0)])
    assert len(preparar_nivel_contratacion(data)) == 2                    # ambos pasan a procesados
    out = leer_csv(data / "final/nivel_contratacion/nivel_contratacion_2025.csv")
    ene = out[(out["fecha_id"] == 20250101) & (out["tipo"] == "Físico")].set_index("accion")["valor"]
    assert ene["Inyeccion"] == -100.0                                     # usa el archivo más reciente
    assert ene["Retiro Libre"] == -30.0 and ene["Retiro Total"] == -50.0  # retiros negativos
    assert set(out["tipo"]) == {"Físico", "Valorizado"}
    assert set(out["accion"]) == {"Inyeccion", "Retiro Libre", "Retiro Regulado", "Retiro Total"}


# ── Suficiencia ───────────────────────────────────────────────────────────────
def test_U16_suficiencia_un_informe_por_anio(data, capsys):
    filas = [("C1", "E1", "Solar", 1, 10.0), ("C2", "E2", "Biogás", "2", 1.0), ("C3", "E3", "Solar", 1, "s/i")]
    escribir_informe_suf(data / "raw/psuf/InformeSUF26_PRO_2605_v2.xlsx", [("C1", "E1", "Solar", 1, 1.0)])
    escribir_informe_suf(data / "raw/psuf/InformeSUF26_PRO_2606_v2.xlsx", filas, primera_columna="CENTRAL PSUF")
    escribir_informe_suf(data / "raw/psuf/InformeSUF25_DEF_v1.xlsx", [("C1", "E1", "Solar", 1, 7.0)])
    escribir_informe_suf(data / "raw/psuf/InformeSUF25_PRO_2512_v9.xlsx", [("C1", "E1", "Solar", 1, 99.0)])
    preparar_psuf(data)
    p26 = leer_csv(data / "final/psuf/psuf_2026.csv")
    assert p26["psuf_mw"].tolist() == [10.0, 1.0]                         # PRO más reciente; sin PSUF no numérico
    assert p26["tecnologia_grupo"].fillna("").tolist() == ["Solar", ""]
    assert "Biogás" in capsys.readouterr().out                            # avisa la tecnología sin homologar
    p25 = leer_csv(data / "final/psuf/psuf_2025.csv")
    assert p25["psuf_mw"].tolist() == [7.0] and p25["estado"].tolist() == ["def"]   # DEF gana a PRO


def test_U17_suficiencia_def_existente_no_se_reemplaza_con_pro(data):
    escribir_informe_suf(data / "raw/psuf/InformeSUF25_DEF_v1.xlsx", [("C1", "E1", "Solar", 1, 7.0)])
    preparar_psuf(data)
    escribir_informe_suf(data / "raw/psuf/InformeSUF25_PRO_2512_v1.xlsx", [("C1", "E1", "Solar", 1, 99.0)])
    preparar_psuf(data)
    assert leer_csv(data / "final/psuf/psuf_2025.csv")["psuf_mw"].tolist() == [7.0]
    assert clave_informe(data / "raw/psuf/procesados/InformeSUF25_PRO_2512_v1.xlsx")[0] == 2025


def test_U17b_suficiencia_formato_pre_def_usa_psuf_def(data):
    ruta = data / "raw/psuf/InformeSUF26_PRO_2606_v2.xlsx"
    df = pd.DataFrame({"CENTRAL PSUF": ["G1A"], "CENTRAL": ["C1"], "EMPRESA": ["E1"], "TECNOLOGÍA": ["Solar"],
                       "SUBSISTEMA": ["1"], "PSUF PRE": [24.5], "PSUF DEF": [14.0], "ID": ["x"]})
    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Resumen", index=False)
    preparar_psuf(data)
    assert leer_csv(data / "final/psuf/psuf_2026.csv")["psuf_mw"].tolist() == [14.0]
