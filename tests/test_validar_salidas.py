"""U25–U39: cada control de validar_salidas y el respaldo/restauración."""
import hashlib
from datetime import date

import pandas as pd
import pytest

from conftest import escribir_cmg_15min, insumos_completos
from scripts.comun import escribir_csv, leer_csv
from scripts.prepara_cmg import preparar_cmg
from scripts.prepara_cp_potencia import preparar_cp_potencia
from scripts.prepara_nivel_contratacion import preparar_nivel_contratacion
from scripts.prepara_psuf import preparar_psuf
from scripts.prepara_sscc import preparar_sscc
from scripts.validar_salidas import respaldar_final, restaurar_final, validar_salidas

HOY = date(2025, 6, 15)


@pytest.fixture
def final(data):
    """data/final válido con dos meses (2025-01 y 2025-02) de cada fuente."""
    insumos_completos(data)
    for fn in (preparar_cmg, preparar_cp_potencia, preparar_psuf, preparar_sscc, preparar_nivel_contratacion):
        fn(data)
    return data


def _validar(data, capsys, **kw):
    kw.setdefault("hoy", HOY)
    ok = validar_salidas(data, **kw)
    return ok, capsys.readouterr().out


def _editar(ruta, fn):
    df = leer_csv(ruta)
    escribir_csv(fn(df), ruta)


def test_U25_datos_limpios_pasan_y_guardan_resumen(final, capsys):
    ok, out = _validar(final, capsys)
    assert ok, out
    assert "0 error(es)" in out
    assert (final / "final/_resumen_validacion.json").exists()


def test_U26_V01_archivo_ajeno_bloquea(final, capsys):
    (final / "final/cmg/copia de cmg.csv").write_text("x")
    ok, out = _validar(final, capsys)
    assert not ok and "[ERROR] V01" in out


def test_U27_V02_columna_faltante_bloquea(final, capsys):
    _editar(final / "final/sscc/sscc_2025.csv", lambda d: d.drop(columns="estado"))
    ok, out = _validar(final, capsys)
    assert not ok and "[ERROR] V02" in out


def test_U28_V03_fila_en_archivo_de_otro_anio_bloquea(final, capsys):
    _editar(final / "final/cp_potencia/cp_potencia_2025.csv",
            lambda d: d.assign(fecha=d["fecha"].str.replace("2025-02", "2024-02"),
                               fecha_id=d["fecha_id"].where(d["fecha_id"] < 20250201, d["fecha_id"] - 10000)))
    ok, out = _validar(final, capsys)
    assert not ok and "[ERROR] V03" in out


def test_U29_V04_mes_futuro_bloquea(final, capsys):
    ok, out = _validar(final, capsys, hoy=date(2025, 1, 20))
    assert not ok and "[ERROR] V04" in out and "2025-02" in out


def test_U30_V05_mes_faltante_solo_avisa(final, capsys):
    escribir_cmg_15min(final / "raw/cmg/cmg2504_15min_formateado.csv", 2025, 4, {"BARRA_A_220": 50.0, "BARRA_B_110": 60.0})
    preparar_cmg(final)
    ok, out = _validar(final, capsys)
    assert ok and "[AVISO] V05" in out and "cmg: faltan 2025-03" in out


def test_U31_V06_clave_cmg_repetida_bloquea(final, capsys):
    _editar(final / "final/cmg/cmg_horario_2025.csv", lambda d: pd.concat([d, d.head(1)]))
    ok, out = _validar(final, capsys)
    assert not ok and "[ERROR] V06" in out


def test_U32_V07_cambio_de_hora_ok_y_mes_incompleto_avisa(final, capsys):
    def ajustar(d):
        extra = d[(d["fecha_id"] == 20250105) & (d["hora"] == 24)].assign(hora=25)   # día de 25 horas
        d = d[~((d["fecha_id"] == 20250106) & (d["hora"] == 24))]                    # día de 23 horas
        return pd.concat([d, extra])
    _editar(final / "final/cmg/cmg_horario_2025.csv", ajustar)
    ok, out = _validar(final, capsys)
    assert ok and "V07" not in out.replace("[OK]    V07", "")
    _editar(final / "final/cmg/cmg_horario_2025.csv", lambda d: d[d["fecha_id"] != 20250210])
    ok, out = _validar(final, capsys)
    assert ok and "[AVISO] V07" in out and "2025-02 tiene 27 de 28 días" in out


def test_U33_V09_potencia_que_no_cuadra_bloquea(final, capsys):
    _editar(final / "final/cp_potencia/cp_potencia_2025.csv",
            lambda d: d.assign(pago_pf_pre=d["pago_pf_pre"].where(d["empresa"] != "EMPRESA_A", -1e6)))
    ok, out = _validar(final, capsys)
    assert not ok and "[ERROR] V09" in out


def test_U34_V10_mezcla_de_estados_bloquea(final, capsys):
    _editar(final / "final/cp_potencia/cp_potencia_2025.csv",
            lambda d: d.assign(estado=d["estado"].where(d["empresa"] != "EMPRESA_A", "def")))
    ok, out = _validar(final, capsys)
    assert not ok and "[ERROR] V10" in out


def test_U35_V11_sscc_signos_y_balance(final, capsys):
    _editar(final / "final/sscc/sscc_2025.csv",
            lambda d: d.assign(valor_clp=d["valor_clp"].where(d["procedimiento"] != "Paga", d["valor_clp"].abs())))
    ok, out = _validar(final, capsys)
    assert not ok and "Paga > 0" in out
    _editar(final / "final/sscc/sscc_2025.csv",
            lambda d: d.assign(valor_clp=d["valor_clp"].where(d["procedimiento"] != "Balance", 5000.0)))
    ok, out = _validar(final, capsys)
    assert not ok and "Balance suma" in out


def test_U36_V12_nivel_contratacion(final, capsys):
    ruta = final / "final/nivel_contratacion/nivel_contratacion_2025.csv"
    _editar(ruta, lambda d: d.assign(valor=d["valor"].where(d["accion"] != "Retiro Total", -999.0)))
    ok, out = _validar(final, capsys)
    assert ok and "[AVISO] V12" in out
    _editar(ruta, lambda d: d.assign(valor=d["valor"].where(d["accion"] != "Retiro Libre", 10.0)))
    ok, out = _validar(final, capsys)
    assert not ok and "retiros positivos" in out


def test_U37_V13_suficiencia(final, capsys):
    ruta = final / "final/psuf/psuf_2025.csv"
    _editar(ruta, lambda d: d.assign(tecnologia_grupo=None))
    ok, out = _validar(final, capsys)
    assert ok and "[AVISO] V13" in out
    _editar(ruta, lambda d: d.assign(psuf_mw=-1.0))
    ok, out = _validar(final, capsys)
    assert not ok and "PSUF negativa" in out


def test_U38_V14_perdida_de_datos_bloquea(final, capsys):
    assert _validar(final, capsys)[0]                                     # guarda el resumen
    _editar(final / "final/sscc/sscc_2025.csv", lambda d: d[d["fecha_id"] < 20250201])
    ok, out = _validar(final, capsys)
    assert not ok and "[ERROR] V14" in out and "se perdieron los meses 2025-02" in out
    (final / "final/sscc/sscc_2025.csv").unlink()
    ok, out = _validar(final, capsys)
    assert not ok and "desapareció" in out


def test_U38b_V15_fuente_atrasada_avisa(final, capsys):
    for m in range(3, 8):
        escribir_cmg_15min(final / f"raw/cmg/cmg25{m:02d}_15min_formateado.csv", 2025, m, {"B": 1.0})
    preparar_cmg(final)
    ok, out = _validar(final, capsys, hoy=date(2025, 8, 1))
    assert ok and "[AVISO] V15" in out and "cp_potencia" in out


def test_U39_restaurar_deja_final_identico(final, tmp_path):
    def huella():
        return {p.relative_to(final): hashlib.md5(p.read_bytes()).hexdigest()
                for p in (final / "final").rglob("*") if p.is_file()}
    antes = huella()
    respaldar_final(final / "final", tmp_path / "respaldo")
    (final / "final/cmg/cmg_horario_2030.csv").write_text("nuevo")
    _editar(final / "final/sscc/sscc_2025.csv", lambda d: d.head(1))
    restaurar_final(final / "final", tmp_path / "respaldo")
    assert huella() == antes
