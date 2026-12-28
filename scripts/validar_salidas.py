"""
validar_salidas.py — Controles de las salidas en data/final/ y respaldo/restauración.

Cada control da [OK], [AVISO] (no bloquea) o [ERROR] (bloquea: main.py restaura
data/final y no mueve los insumos a procesados/).

  V01  Solo archivos <prefijo>_AAAA.csv en cada carpeta de data/final            ERROR
  V02  Columnas esperadas en cada salida                                          ERROR
  V03  Cada fila en el archivo de su año; fecha_id coincide con fecha             ERROR
  V04  Sin meses futuros                                                          ERROR
  V05  Meses faltantes entre el primero y el último de cada fuente                AVISO
  V06  CMg: sin claves (fecha, hora, barra) repetidas ni CMg vacío                ERROR
  V07  CMg: meses con días faltantes; días con horas distintas de 23/24/25        AVISO
  V08  CMg fuera de rango [0, 1000] USD/MWh                                       AVISO
  V09  Potencia: el pago vigente (def si existe, si no pre) suma ≈ 0 cada mes     ERROR
  V10  Potencia: un estado por mes; 'def' con pago_pf_def y 'pre' sin él          ERROR
  V11  SSCC: Paga ≤ 0, Recibe ≥ 0 y Balance mensual ≈ 0                           ERROR
  V12  Nivel de contratación: retiros ≤ 0 (ERROR); Total = Libre + Regulado (AVISO)
  V13  Suficiencia: PSUF ≥ 0 (ERROR); tecnologías sin homologar (AVISO)
  V14  Ninguna salida pierde meses ni más de 5% de filas por año respecto
       de la última corrida válida (_resumen_validacion.json)                     ERROR
  V16  Suficiencia: el valor vigente coincide con el historial (ERROR);
       meses faltantes o solo preliminares en el acumulado (AVISO)
  V15  Fuentes mensuales con más de 3 meses de atraso respecto de la más al día   AVISO

Uso (desde la carpeta del proyecto):
  python -m scripts.validar_salidas              # valida y, si no hay errores, guarda el resumen
  python -m scripts.validar_salidas --no-guardar
"""
from __future__ import annotations

import argparse
import calendar
import json
import re
import shutil
import sys
import time
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import pandas as pd

from scripts import (prepara_cmg, prepara_cp_potencia, prepara_nivel_contratacion,
                     prepara_psuf, prepara_sscc)
from scripts.comun import DATA_DIR, FUENTES

# ── Umbrales ──────────────────────────────────────────────────────────────────
CMG_MIN, CMG_MAX       = 0.0, 1000.0     # USD/MWh (V08, aviso)
HORAS_VALIDAS          = {23, 24, 25}    # días con cambio de hora (V07)
TOL_BALANCE_CLP        = 1000.0          # V09 y V11: tolerancia absoluta mínima
TOL_BALANCE_REL        = 1e-6            # V09: tolerancia relativa a Σ|pagos|
TOL_NC                 = 1.0             # V12: kWh o CLP
CAIDA_FILAS_MAX        = 0.05            # V14
ATRASO_MAX_MESES       = 3               # V15
ARCHIVO_RESUMEN        = "_resumen_validacion.json"

SALIDAS = {   # fuente → (prefijo, columnas)
    "cmg":                (prepara_cmg.PREFIJO, prepara_cmg.COLUMNAS),
    "cp_potencia":        (prepara_cp_potencia.PREFIJO, prepara_cp_potencia.COLUMNAS),
    "psuf":               (prepara_psuf.PREFIJO, prepara_psuf.COLUMNAS),
    "sscc":               (prepara_sscc.PREFIJO, prepara_sscc.COLUMNAS),
    "nivel_contratacion": (prepara_nivel_contratacion.PREFIJO, prepara_nivel_contratacion.COLUMNAS),
}
MENSUALES = ("cmg", "cp_potencia", "sscc", "nivel_contratacion")


# ── Resultados ────────────────────────────────────────────────────────────────
@dataclass
class Resultado:
    id: str
    descripcion: str
    errores: list[str] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)

    def imprimir(self) -> None:
        if not self.errores and not self.avisos:
            print(f"[OK]    {self.id} {self.descripcion}")
        for e in self.errores:
            print(f"[ERROR] {self.id} {self.descripcion}: {e}")
        for a in self.avisos:
            print(f"[AVISO] {self.id} {self.descripcion}: {a}")


def _meses_texto(meses) -> str:
    meses = sorted(meses)
    txt = ", ".join(f"{m // 100}-{m % 100:02d}" for m in meses[:12])
    return txt + (f" … (+{len(meses) - 12})" if len(meses) > 12 else "")


def _rango_meses(desde: int, hasta: int) -> list[int]:
    out, a, m = [], desde // 100, desde % 100
    while a * 100 + m <= hasta:
        out.append(a * 100 + m)
        a, m = (a + 1, 1) if m == 12 else (a, m + 1)
    return out


def _leer(ruta: Path, **kwargs) -> pd.DataFrame:
    return pd.read_csv(ruta, float_precision="round_trip", encoding="utf-8", **kwargs)


# ── Validación ────────────────────────────────────────────────────────────────
def validar_salidas(data_dir: Path | None = None, hoy: date | None = None,
                    guardar_resumen: bool = True) -> bool:
    """Ejecuta los controles. Devuelve True si no hay errores bloqueantes."""
    data_dir = data_dir or DATA_DIR
    final = data_dir / "final"
    hoy = hoy or date.today()
    mes_actual = hoy.year * 100 + hoy.month
    R = {i: Resultado(i, d) for i, d in [
        ("V01", "Solo <prefijo>_AAAA.csv en data/final"),
        ("V02", "Columnas esperadas"),
        ("V03", "Filas en el archivo de su año"),
        ("V04", "Sin meses futuros"),
        ("V05", "Meses continuos"),
        ("V06", "CMg sin claves repetidas ni vacíos"),
        ("V07", "CMg con días y horas completos"),
        ("V08", f"CMg dentro de [{CMG_MIN:g}, {CMG_MAX:g}] USD/MWh"),
        ("V09", "Potencia: pagos del mes suman ≈ 0"),
        ("V10", "Potencia: estado coherente"),
        ("V11", "SSCC: signos y balance mensual"),
        ("V12", "Nivel de contratación: retiros"),
        ("V13", "Suficiencia"),
        ("V14", "Sin pérdida de datos respecto de la corrida anterior"),
        ("V15", "Fuentes al día"),
        ("V16", "Suficiencia: vigente e historial"),
    ]}

    resumen: dict[str, dict[str, dict]] = {}   # fuente → año → {meses, filas}
    datos: dict[str, pd.DataFrame] = {}

    for fuente in FUENTES:
        prefijo, columnas = SALIDAS[fuente]
        carpeta = final / fuente
        patron = re.compile(rf"^{re.escape(prefijo)}_(\d{{4}})\.csv$")
        archivos = sorted(carpeta.iterdir()) if carpeta.exists() else []
        validos = [(int(m.group(1)), p) for p in archivos if p.is_file() and (m := patron.match(p.name))]
        extra = [p.name for p in archivos if not (p.is_file() and patron.match(p.name))]
        if extra:
            R["V01"].errores.append(f"{fuente}: archivos/carpetas inesperados {extra}")
        if not validos:
            R["V01"].errores.append(f"{fuente}: no hay salidas en {carpeta}")
            continue

        resumen[fuente] = {}
        partes = []
        for anio, ruta in validos:
            cab = list(_leer(ruta, nrows=0).columns)
            if cab != columnas:
                R["V02"].errores.append(f"{ruta.name}: {cab} (se esperaba {columnas})")
                continue
            if fuente == "cmg":
                df = _leer(ruta, usecols=["fecha_id", "hora", "barra", "cmg_usd_mwh"],
                           dtype={"barra": "category"})
                _controles_cmg(df, ruta.name, R)
            else:
                df = _leer(ruta)
                partes.append(df)

            if fuente == "psuf":
                malos = int((df["anio"] != anio).sum())
                meses = {anio * 100 + 1}
            else:
                malos = int((df["fecha_id"] // 10000 != anio).sum())
                if "fecha" in df.columns:
                    fid = pd.to_datetime(df["fecha"], format="%Y-%m-%d", errors="coerce")
                    malos += int((fid.dt.strftime("%Y%m%d") != df["fecha_id"].astype(str)).sum())
                meses = set(int(m) for m in (df["fecha_id"] // 100).unique())
            if malos:
                R["V03"].errores.append(f"{ruta.name}: {malos:,} filas de otro año o con fecha_id ≠ fecha")
            futuros = sorted(m for m in meses if m > mes_actual)
            if futuros:
                R["V04"].errores.append(f"{ruta.name}: meses futuros {_meses_texto(futuros)}")
            resumen[fuente][str(anio)] = {"meses": sorted(meses), "filas": int(len(df))}

        if partes:
            datos[fuente] = pd.concat(partes, ignore_index=True)

        if fuente in MENSUALES and resumen[fuente]:
            todos = sorted(m for a in resumen[fuente].values() for m in a["meses"])
            faltan = sorted(set(_rango_meses(todos[0], todos[-1])) - set(todos))
            if faltan:
                R["V05"].avisos.append(f"{fuente}: faltan {_meses_texto(faltan)}")

    if "cp_potencia" in datos:
        _controles_potencia(datos["cp_potencia"], R)
    if "sscc" in datos:
        _controles_sscc(datos["sscc"], R)
    if "nivel_contratacion" in datos:
        _controles_nivel(datos["nivel_contratacion"], R)
    if "psuf" in datos:
        _controles_psuf(datos["psuf"], R)
    _control_historial_psuf(final, resumen, mes_actual, R)

    ruta_resumen = final / ARCHIVO_RESUMEN
    _control_perdida(resumen, ruta_resumen, R["V14"])
    _control_atraso(resumen, R["V15"])

    print()
    for r in R.values():
        r.imprimir()
    n_err = sum(len(r.errores) for r in R.values())
    n_av = sum(len(r.avisos) for r in R.values())
    print(f"\nValidación: {n_err} error(es), {n_av} aviso(s).")
    _imprimir_ultimo_mes(resumen)

    if n_err == 0 and guardar_resumen:
        ruta_resumen.parent.mkdir(parents=True, exist_ok=True)
        ruta_resumen.write_text(json.dumps(resumen, indent=1), encoding="utf-8")
    return n_err == 0


# ── Controles por fuente ──────────────────────────────────────────────────────
def _controles_cmg(df: pd.DataFrame, nombre: str, R: dict) -> None:
    rep = int(df.duplicated(["fecha_id", "hora", "barra"]).sum())
    vacios = int(df["cmg_usd_mwh"].isna().sum())
    if rep:
        R["V06"].errores.append(f"{nombre}: {rep:,} claves (fecha, hora, barra) repetidas")
    if vacios:
        R["V06"].errores.append(f"{nombre}: {vacios:,} valores de CMg vacíos")

    dias = pd.Series(df["fecha_id"].unique())
    por_mes = dias.groupby(dias // 100).size()
    for mes, n in por_mes.items():
        esperados = calendar.monthrange(mes // 100, mes % 100)[1]
        if n < esperados:
            R["V07"].avisos.append(f"{nombre}: {mes // 100}-{mes % 100:02d} tiene {n} de {esperados} días")
    horas = df.groupby("fecha_id")["hora"].nunique()
    raros = horas[~horas.isin(HORAS_VALIDAS)]
    if len(raros):
        R["V07"].avisos.append(f"{nombre}: {len(raros)} día(s) con horas fuera de 23/24/25, "
                               f"ej. {dict(list(raros.items())[:5])}")

    fuera = df[(df["cmg_usd_mwh"] < CMG_MIN) | (df["cmg_usd_mwh"] > CMG_MAX)]
    if len(fuera):
        R["V08"].avisos.append(f"{nombre}: {len(fuera):,} valores fuera de rango "
                               f"(mín {fuera['cmg_usd_mwh'].min():.1f}, máx {fuera['cmg_usd_mwh'].max():.1f})")


def _controles_potencia(df: pd.DataFrame, R: dict) -> None:
    mes = df["fecha_id"] // 100
    vigente = df["pago_pf_def"].where(df["estado"] == "def", df["pago_pf_pre"])
    g = pd.DataFrame({"suma": vigente, "abs": vigente.abs()}).groupby(mes).sum()
    tol = (g["abs"] * TOL_BALANCE_REL).clip(lower=TOL_BALANCE_CLP)
    malos = g[g["suma"].abs() > tol]
    for m, fila in malos.iterrows():
        R["V09"].errores.append(f"{m // 100}-{m % 100:02d}: suma {fila['suma']:,.0f} $ (tolerancia {tol[m]:,.0f})")

    estados = df.groupby(mes)["estado"].nunique()
    for m in estados[estados > 1].index:
        R["V10"].errores.append(f"{m // 100}-{m % 100:02d}: mezcla estados 'pre' y 'def'")
    pre_con_def = df[(df["estado"] == "pre") & df["pago_pf_def"].notna()]
    if len(pre_con_def):
        R["V10"].errores.append(f"{len(pre_con_def)} filas 'pre' con pago_pf_def")
    def_sin = df[df["estado"] == "def"].groupby(mes)["pago_pf_def"].count()
    for m in def_sin[def_sin == 0].index:
        R["V10"].errores.append(f"{m // 100}-{m % 100:02d}: 'def' sin ningún pago_pf_def")
    otros = set(df["estado"].unique()) - {"pre", "def"}
    if otros:
        R["V10"].errores.append(f"estados desconocidos {sorted(otros)}")


def _controles_sscc(df: pd.DataFrame, R: dict) -> None:
    v = df["valor_clp"]
    paga_pos = df[(df["procedimiento"] == "Paga") & (v > 0)]
    recibe_neg = df[(df["procedimiento"] == "Recibe") & (v < 0)]
    if len(paga_pos):
        R["V11"].errores.append(f"{len(paga_pos)} filas con Paga > 0")
    if len(recibe_neg):
        R["V11"].errores.append(f"{len(recibe_neg)} filas con Recibe < 0")
    bal = df[df["procedimiento"] == "Balance"].groupby("fecha_id")["valor_clp"].sum()
    for fid, s in bal[bal.abs() > TOL_BALANCE_CLP].items():
        R["V11"].errores.append(f"{fid // 10000}-{fid // 100 % 100:02d}: Balance suma {s:,.0f} $")
    otros = set(df["procedimiento"].unique()) - set(prepara_sscc.PROCEDIMIENTOS)
    if otros:
        R["V11"].errores.append(f"procedimientos desconocidos {sorted(otros)}")


def _controles_nivel(df: pd.DataFrame, R: dict) -> None:
    ret = df[df["accion"].str.startswith("Retiro") & (df["valor"] > 0)]
    if len(ret):
        R["V12"].errores.append(f"{len(ret)} retiros positivos")
    w = df.pivot_table(index=["fecha_id", "empresa", "tipo"], columns="accion",
                       values="valor", aggfunc="sum")
    if {"Retiro Total", "Retiro Libre", "Retiro Regulado"} <= set(w.columns):
        dif = (w["Retiro Total"] - w["Retiro Libre"] - w["Retiro Regulado"]).abs()
        malos = dif[dif > TOL_NC]
        if len(malos):
            ej = [f"{i[1]} {i[0] // 100} {i[2]}" for i in malos.index[:3]]
            R["V12"].avisos.append(f"{len(malos)} casos con Retiro Total ≠ Libre + Regulado "
                                   f"(máx {malos.max():,.0f}), ej. {ej}")


def _controles_psuf(df: pd.DataFrame, R: dict) -> None:
    neg = df[df["psuf_mw"] < 0]
    if len(neg):
        R["V13"].errores.append(f"{len(neg)} centrales con PSUF negativa")
    sin = df[df["tecnologia_grupo"].isna()]
    if len(sin):
        R["V13"].avisos.append(f"{len(sin)} centrales sin tecnologia_grupo "
                               f"({sorted(sin['tecnologia'].astype(str).unique())[:8]}); "
                               f"agregar a raw/diccionarios/{prepara_psuf.ARCHIVO_HOMOLOGACION}")


def _control_historial_psuf(final: Path, resumen: dict, mes_actual: int, R: dict) -> None:
    nombre = prepara_psuf.HISTORIAL
    rutas = sorted((final / nombre).glob(f"{nombre}_*.csv"))
    if not rutas:
        R["V16"].avisos.append(f"no hay {nombre}; se crea al cargar un informe de suficiencia")
        return
    resumen[nombre] = {}
    for ruta in rutas:
        cab = list(_leer(ruta, nrows=0).columns)
        if cab != prepara_psuf.COLUMNAS_HISTORIAL:
            R["V02"].errores.append(f"{ruta.name}: {cab} (se esperaba {prepara_psuf.COLUMNAS_HISTORIAL})")
            continue
        hist = prepara_psuf.leer_historial(ruta)
        anio = int(hist["anio"].iloc[0])
        periodos = sorted(int(p) for p in hist["periodo"].unique())
        resumen[nombre][str(anio)] = {"meses": periodos, "filas": int(len(hist))}
        mensuales = hist.loc[hist["tipo"] == prepara_psuf.MENSUAL, "periodo"].unique()
        if futuros := [int(p) for p in mensuales if p > mes_actual]:
            R["V04"].errores.append(f"{ruta.name}: meses futuros {_meses_texto(futuros)}")

        vigente = final / prepara_psuf.PREFIJO / f"{prepara_psuf.PREFIJO}_{anio}.csv"
        if not vigente.exists():
            R["V16"].errores.append(f"{ruta.name}: falta {vigente.name}")
            continue
        if not prepara_psuf.vigente_protegido(vigente, hist):
            real, esperado = _leer(vigente), prepara_psuf.calcular_vigente(hist)
            if len(real) != len(esperado) or abs(real["psuf_mw"].sum() - esperado["psuf_mw"].sum()) > 1e-3:
                R["V16"].errores.append(
                    f"{vigente.name}: {len(real):,} centrales y {real['psuf_mw'].sum():,.1f} MW; según el "
                    f"historial son {len(esperado):,} y {esperado['psuf_mw'].sum():,.1f} MW")

        uso = prepara_psuf.calculos_en_uso(hist)
        if hist.loc[hist["en_uso"] == 1, "horas"].iloc[0] > prepara_psuf.HORAS_VENTANA_ANUAL:
            continue
        meses = [p for _, p, _ in uso]
        if faltan := sorted(set(range(anio * 100 + 1, meses[-1] + 1)) - set(meses)):
            R["V16"].avisos.append(
                f"{anio}: el acumulado no incluye {_meses_texto(faltan)}; descargar con python -m "
                f"scripts.scraper.descargador psuf-informes --desde {anio}-01 --hasta {anio}-{meses[-1] % 100:02d}")
        if pre := [p for _, p, v in uso if int(v.split(".")[0]) == 1]:
            R["V16"].avisos.append(f"{anio}: {_meses_texto(pre)} usa la versión 1 (balance preliminar)")


def _control_perdida(resumen: dict, ruta: Path, r: Resultado) -> None:
    if not ruta.exists():
        r.avisos.append(f"sin corrida anterior ({ruta.name} no existe); se creará si no hay errores")
        return
    previo = json.loads(ruta.read_text(encoding="utf-8"))
    for fuente, anios in previo.items():
        for anio, ant in anios.items():
            act = resumen.get(fuente, {}).get(anio)
            if act is None:
                r.errores.append(f"{fuente} {anio}: el archivo desapareció")
                continue
            perdidos = sorted(set(ant["meses"]) - set(act["meses"]))
            if perdidos:
                r.errores.append(f"{fuente} {anio}: se perdieron los meses {_meses_texto(perdidos)}")
            # psuf cambia de filas al agrupar unidades o reliquidar; lo cubren V16 y su historial.
            if fuente != prepara_psuf.PREFIJO and act["filas"] < ant["filas"] * (1 - CAIDA_FILAS_MAX):
                r.errores.append(f"{fuente} {anio}: filas bajaron de {ant['filas']:,} a {act['filas']:,}")


def _ultimos(resumen: dict) -> dict[str, int]:
    return {f: max(m for a in anios.values() for m in a["meses"])
            for f, anios in resumen.items() if anios}


def _control_atraso(resumen: dict, r: Resultado) -> None:
    ult = {f: m for f, m in _ultimos(resumen).items() if f in MENSUALES}
    if not ult:
        return
    tope = max(ult.values())
    for f, m in ult.items():
        atraso = len(_rango_meses(m, tope)) - 1
        if atraso > ATRASO_MAX_MESES:
            r.avisos.append(f"{f}: último mes {m // 100}-{m % 100:02d}, {atraso} meses detrás")


def _imprimir_ultimo_mes(resumen: dict) -> None:
    ult = _ultimos(resumen)
    if ult:
        print("Último período por fuente: " + ", ".join(
            f"{f} {m // 100}" + ("" if f == "psuf" else f"-{m % 100:02d}") for f, m in ult.items()))


# ── Respaldo y restauración ───────────────────────────────────────────────────
def respaldar_final(final_dir: Path, respaldo_dir: Path) -> None:
    """Copia data/final a una carpeta local (fuera de OneDrive, para evitar bloqueos)."""
    destino = respaldo_dir / "final"
    if final_dir.exists():
        shutil.copytree(final_dir, destino)
    else:
        destino.mkdir(parents=True)
    print(f"[INFO]  Respaldo de data/final en {respaldo_dir}")


def _con_reintentos(fn, *args, intentos: int = 5) -> None:
    for i in range(intentos):
        try:
            return fn(*args)
        except PermissionError:
            if i == intentos - 1:
                raise
            time.sleep(1.0 + i)


def restaurar_final(final_dir: Path, respaldo_dir: Path) -> None:
    """Deja data/final como estaba en el respaldo (archivo por archivo, sin borrar carpetas)."""
    origen = respaldo_dir / "final"
    if not origen.exists():
        print(f"[ERROR] No se encontró el respaldo en {respaldo_dir}; no se pudo restaurar.")
        return
    respaldados = {p.relative_to(origen) for p in origen.rglob("*") if p.is_file()}
    for p in sorted(final_dir.rglob("*")) if final_dir.exists() else []:
        if p.is_file() and p.relative_to(final_dir) not in respaldados:
            _con_reintentos(p.unlink)
    for rel in respaldados:
        destino = final_dir / rel
        destino.parent.mkdir(parents=True, exist_ok=True)
        _con_reintentos(shutil.copy2, origen / rel, destino)
    print(f"[INFO]  data/final restaurado desde el respaldo ({len(respaldados)} archivos).")


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Valida las salidas de data/final")
    p.add_argument("--no-guardar", action="store_true", help="No actualiza el resumen de la corrida")
    args = p.parse_args(argv)
    return 0 if validar_salidas(guardar_resumen=not args.no_guardar) else 1


if __name__ == "__main__":
    sys.exit(main())
