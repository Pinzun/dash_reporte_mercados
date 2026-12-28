# tests/conftest.py
"""
Fixtures y generadores de archivos sintéticos con el mismo diseño que los reales
del CEN (CSV de CMg, cuadros de pago de potencia y SSCC, nivel de contratación,
informe de suficiencia). Valores inventados, sin datos de empresas reales.

Todas las pruebas trabajan en carpetas temporales: nunca leen ni escriben data/.
El scraper se prueba sin red (servidor HTTP simulado).
"""
from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

from scripts.comun import asegurar_carpetas  # noqa: E402

MESES_ABREV = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def dias(anio: int, mes: int) -> list[pd.Timestamp]:
    inicio = pd.Timestamp(anio, mes, 1)
    return list(pd.date_range(inicio, inicio + pd.offsets.MonthEnd(0)))


# ── CMg ───────────────────────────────────────────────────────────────────────
def escribir_cmg_15min(path: Path, anio: int, mes: int, barras: dict[str, float],
                       formato: str = "2508", dias_mes: list[pd.Timestamp] | None = None) -> Path:
    """
    CSV de 15 minutos del CEN. Cada barra tiene un valor base; el cuarto de hora q
    (0..3) vale base + q, así el promedio horario es base + 1.5.
    formato: '2508' (nombre_barra_cmg, ;), '2412' (BARRA, CMg[USD/MWh]), '2408' (BARRA, mills/kWh).
    """
    filas = []
    for d in dias_mes or dias(anio, mes):
        for h in range(1, 25):
            for q, minuto in enumerate((0, 15, 30, 45)):
                for b, base in barras.items():
                    filas.append((int(d.strftime("%Y%m%d")), h, minuto, b, base + q))
    df = pd.DataFrame(filas, columns=["FECHA", "HORA", "MINUTO", "barra", "cmg"])
    if formato == "2508":
        df = df.assign(nombre_barra=df["barra"].str[:8], tension=220, **{"CMg[CLP/KWh]": 1.0},
                       INTERVALO=15, **{"Cuarto de Hora": 1}, USD=900.0)
        df = df.rename(columns={"barra": "nombre_barra_cmg", "cmg": "CMg[USD/MWh]"})
        df = df[["nombre_barra", "tension", "FECHA", "HORA", "MINUTO", "CMg[CLP/KWh]",
                 "CMg[USD/MWh]", "INTERVALO", "Cuarto de Hora", "nombre_barra_cmg", "USD"]]
    elif formato == "2412":
        df = df.rename(columns={"barra": "BARRA", "cmg": "CMg[USD/MWh]"}).assign(**{"CMg[CLP/KWh]": 1.0}, USD=900.0)
    elif formato == "2408":
        df = df.rename(columns={"barra": "BARRA", "cmg": "CMg[mills/kWh]"}).assign(**{"CMg[$/KWh]": 1.0}, USD=900.0)
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(path, sep=";", index=False, encoding="latin-1")
    return path


# ── Potencia ──────────────────────────────────────────────────────────────────
def escribir_cuadro_mensual(path: Path, mes: pd.Timestamp, pagos: dict[str, float]) -> Path:
    """BPre Cuadro de Pago_mmmAA_*.xlsm: hoja '01. CUADRO DE PAGOS Pre-AA', mes en E1, encabezado fila 3."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"01. CUADRO DE PAGOS Pre-{mes:%y}"
    ws.append([None, ws.title, None, "Mes", datetime(mes.year, mes.month, 1), None, None, None,
               f"Balance Potencia de Suficiencia {MESES_ABREV[mes.month - 1]}-{mes:%y}"])
    ws.append([None, None, None, None, 0.0, 0.0])
    ws.append([None, None, None, "Empresa", "Suma de Pago PF Def sin aj ($)", "Pago de PF Def ($)",
               None, None, "Empresa", "Paga", "Recibe", "Neto"])
    for emp, v in pagos.items():
        ws.append([None, emp, None, emp, v * 1.001, v, None, None, emp,
                   v if v < 0 else None, v if v > 0 else None, v])
    wb.create_sheet("00. PORTADA")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def escribir_cuadro_anual(path: Path, filas: list[tuple]) -> Path:
    """CP_Potencia_AA_def.xlsm: hoja '03. CUADRO DE PAGOS'. filas: (mes Timestamp, empresa, pre, def)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "03. CUADRO DE PAGOS"
    ws.append([None] * 8 + ["Balance Potencia de Suficiencia"])
    ws.append([None] * 12 + ["VOLVER AL ÍNDICE"])
    ws.append([None, "Mes", "Empresa", "Suma de Pago PF ($)", "Suma de Pago PF Def sin aj ($)",
               "Pago de PF Def ($)", "Reliquidación ($)", None, "Mes", "Empresa", "Paga", "Recibe"])
    for mes, emp, pre, dfn in filas:
        m = datetime(mes.year, mes.month, 1)
        ws.append([emp, m, emp, pre, dfn, dfn, dfn - pre, None, m, emp, None, None, dfn - pre])
    wb.create_sheet("01. RELIQUIDACIÓN ENE-DIC")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


# ── SSCC ──────────────────────────────────────────────────────────────────────
def escribir_sscc(path: Path, mes: pd.Timestamp, filas: list[tuple]) -> Path:
    """
    1_CUADROS_PAGO_SSCC_AAMM_def.xlsm: hoja '01.SSCC_Recurso_Técnico', mes en D1, encabezado fila 8.
    filas: (concepto, empresa, recibe, paga) con paga ≥ 0 como en el original; balance = recibe - paga.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "01.SSCC_Recurso_Técnico"
    ws.append([None, None, "Mes", datetime(mes.year, mes.month, 1)])
    ws.append([None] * 6 + [-1])
    ws.append([None, None, "Total", None, None, 0.0, 0.0])
    ws.append([None, None, "Positivo", None, None, 1.0, 1.0])
    ws.append([None, None, "Negativo", None, None, -1.0, -1.0])
    ws.append([None] * 8 + [f"Balance SSCC Recurso Técnico {MESES_ABREV[mes.month - 1]}-yy"])
    ws.append(["#N/A", None, None, None, None, "Datos", "Datos"])
    ws.append([None, "Concepto", "Empresa", "RECIBE", "PAGA", " SEN", "TOTAL", None, "Empresa", "Paga", "Recibe"])
    for i, (concepto, emp, recibe, paga) in enumerate(filas):
        ws.append([i, concepto, emp, recibe, paga, recibe - paga, recibe - paga, None, emp, -paga, recibe])
    wb.create_sheet("RESULTADO", 0)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def filas_sscc_balanceadas(escala: float = 1.0) -> list[tuple]:
    """Dos empresas que se pagan entre sí: el Balance del mes suma 0."""
    return [("CPF(+)", "EMPRESA_A", 0.0, 100.0 * escala),
            ("CPF(+)", "EMPRESA_B", 100.0 * escala, 0.0),
            ("SC_SSCC", "EMPRESA_A", 30.0 * escala, 0.0),
            ("SC_SSCC", "EMPRESA_B", 0.0, 30.0 * escala)]


# ── Nivel de contratación ─────────────────────────────────────────────────────
COLUMNAS_NC = ["Año-mes", "Empresa", "RUT", "Inyeccion mensual [kWh]", "Retiro Libre mensual [kWh]",
               "Retiro Regulado mensual [kWh]", "Retiro Total mensual [kWh]", "Nivel Contratacion Físico % 1",
               "Inyeccion mensual [CLP]", "Retiro Libre mensual [CLP]", "Retiro Regulado mensual [CLP]",
               "Retiro Total mensual [CLP]", "Nivel Contratacion Valorizado % 1"]


def escribir_nivel_contratacion(path: Path, filas: list[tuple]) -> Path:
    """Nivel-de-Contratacion-AAMM-vN.xlsx, hoja 'CONTRATACIÓN'. filas: (aamm int, empresa, inyeccion, libre, regulado)."""
    registros = []
    for aamm, emp, iny, lib, reg in filas:
        registros.append([aamm, emp, "1-9", iny, lib, reg, lib + reg, 0.5,
                          iny * 10, lib * 10, reg * 10, (lib + reg) * 10, 0.5])
    df = pd.DataFrame(registros, columns=COLUMNAS_NC)
    df[None] = None
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="CONTRATACIÓN", index=False)
        pd.DataFrame({"x": [1]}).to_excel(w, sheet_name="Ventas y Generación", index=False)
    return path


# ── Suficiencia ───────────────────────────────────────────────────────────────
def escribir_informe_suf(path: Path, filas: list[tuple], primera_columna: str = "Clave Psuf") -> Path:
    """InformeSUFAA_*.xlsx, hoja 'Resumen'. filas: (central, empresa, tecnologia, subsistema, psuf)."""
    df = pd.DataFrame([(f"C{i}", *f) for i, f in enumerate(filas)],
                      columns=[primera_columna, "CENTRAL", "EMPRESA", "TECNOLOGÍA", "SUBSISTEMA", "PSUF"])
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        pd.DataFrame({"x": [1]}).to_excel(w, sheet_name="PSUF_Subsis1", index=False)
        df.to_excel(w, sheet_name="Resumen", index=False)
    return path


def escribir_psuficiencia(path: Path, filas: list[tuple], mes: pd.Timestamp, hoja: str = "Resultados",
                          columnas_psuf: tuple[str, str] = ("Psuf_pre [MW]", "Psuf_def [MW]"),
                          anual: bool = False, demanda: float | None = None) -> Path:
    """PSuficiencia_PreAAMM_vN.xlsx (desde 2510). filas: (id, empresa, unidad, tecnologia, subsistema, psuf_def)."""
    df = pd.DataFrame([(*f[:5], f[5] * 1.8, f[5]) for f in filas],
                      columns=["Potencia id", "Nombre empresa", "Nombre unidad generadora",
                               "Tipo tecnologia", "Subsistema", *columnas_psuf])
    ini = pd.Timestamp(mes.year, 1, 1) if anual else mes
    fin = pd.Timestamp(mes.year + 1, 1, 1) if anual else mes + pd.offsets.MonthBegin(1)
    total = sum(f[5] for f in filas) if demanda is None else demanda
    par = pd.DataFrame([("Calculo", "Preliminar Mensual"), ("Periodo", mes.to_pydatetime()), ("Version", "v2"),
                        ("Fecha Inicial", ini.to_pydatetime()), ("Fecha Final", fin.to_pydatetime()),
                        ("Demanda punta s1 [MW]", 1.0), ("Demanda final s1 [MW]", total),
                        ("Demanda final s2 [MW]", 0.0)], columns=["Parametro", "Valores"])
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        par.to_excel(w, sheet_name="Parametros", index=False)
        df.to_excel(w, sheet_name=hoja, index=False)
    return path


def escribir_homologacion(path: Path, pares: dict[str, str]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    pd.DataFrame({"Tec1": list(pares), "Tecnología": list(pares.values())}).to_excel(path, index=False)
    return path


HOMOLOGACION = {"Solar": "Solar", "PMGD Solar": "Solar", "Eólica": "Eólica", "Térmica": "Térmica"}


# ── Fixtures ──────────────────────────────────────────────────────────────────
@pytest.fixture
def data(tmp_path) -> Path:
    """Árbol data/ vacío (raw/<fuente>/procesados, final/<fuente>, diccionario de homologación)."""
    d = tmp_path / "data"
    asegurar_carpetas(d)
    escribir_homologacion(d / "raw" / "diccionarios" / "Homologación potencia.xlsx", HOMOLOGACION)
    return d


def insumos_completos(data: Path, anio: int = 2025, meses: tuple[int, ...] = (1, 2)) -> None:
    """Deja en data/raw un insumo válido de cada fuente para los meses indicados."""
    for m in meses:
        mes = pd.Timestamp(anio, m, 1)
        escribir_cmg_15min(data / f"raw/cmg/cmg{anio % 100:02d}{m:02d}_15min_formateado.csv",
                           anio, m, {"BARRA_A_220": 50.0, "BARRA_B_110": 60.0})
        escribir_cuadro_mensual(data / f"raw/cp_potencia/BPre Cuadro de Pago_{MESES_ABREV[m - 1]}{anio % 100}_v5_def.xlsm",
                                mes, {"EMPRESA_A": -150.0, "EMPRESA_B": 100.0, "EMPRESA_C": 50.0})
        escribir_sscc(data / f"raw/sscc/1_CUADROS_PAGO_SSCC_{anio % 100}{m:02d}_def.xlsm", mes, filas_sscc_balanceadas(m))
    aamm = [anio % 100 * 100 + m for m in meses]
    escribir_nivel_contratacion(data / f"raw/nivel_contratacion/Nivel-de-Contratacion-{aamm[-1]}-v1.xlsx",
                                [(x, e, 1000.0, 300.0, 200.0) for x in aamm for e in ("EMPRESA_A", "EMPRESA_B")])
    escribir_informe_suf(data / f"raw/psuf/InformeSUF{anio % 100}_DEF_v1.xlsx",
                         [("CENTRAL 1", "EMPRESA_A", "Solar", 1, 10.0), ("CENTRAL 2", "EMPRESA_B", "Eólica", 2, 5.5)])


@pytest.fixture
def data_con_insumos(data) -> Path:
    insumos_completos(data)
    return data
