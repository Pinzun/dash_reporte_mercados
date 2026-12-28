"""
prepara_psuf.py — Potencia de suficiencia por central (informes del CEN).

Insumos (data/raw/psuf/), vienen en el ZIP Balance_Psuf, carpeta 2.1:
  - InformeSUFAA_{DEF|PRO}[_AAMM][_vN…].xlsx, hoja "Resumen"                 (hasta 2509)
  - PSuficiencia_PreAAMM_vN….xlsx, hoja "Resultados" (2510: "Factores")      (desde 2510)
  La reliquidación anual se carga a mano (InformeSUFAA_DEF…; también se acepta
  PSuficiencia_DefAA…, nombre supuesto: aún no se ha visto uno publicado).
Diccionario: data/raw/diccionarios/Homologación potencia.xlsx (Tec1 → Tecnología)

Salidas:
  1. data/final/psuf_historial/psuf_historial_AAAA.csv — todos los cálculos, por unidad.
     Un cálculo se identifica por (tipo, periodo, versión); solo se reemplaza a sí mismo.
     en_uso = 1 en los cálculos que forman el valor vigente (filtrar por en_uso = 1 para
     no sumar dos versiones del mismo mes).
  2. data/final/psuf/psuf_AAAA.csv — valor vigente, una fila por central. Se elige:
       a) la última reliquidación anual                                 estado = def
       b) si no hay: el último mensual, si su ventana es el año         estado = pre
       c) si no: promedio de los mensuales ponderado por horas          estado = acumulado
          Σ(PSUF_mes × horas_mes) / Σ horas_mes, con 0 MW en los meses en que la unidad
          no aparece. Es una estimación, no reemplaza la reliquidación del CEN.
     Si un mes tiene PSuficiencia e InformeSUF se usa PSuficiencia: los nombres y tecnologías
     difieren entre formatos y mezclarlos dividiría centrales.
     Hasta 2025 cada mensual recalcula el año completo; desde 2026 cubre solo su mes.

Central: unidades con igual ID de central (5 dígitos), tecnología, subsistema y nombre
sin el sufijo de unidad (HE RALCO U1 y U2 → HE RALCO).
"""
from __future__ import annotations

import calendar
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path

import pandas as pd

from scripts.comun import (
    DICCIONARIOS_DIR, PROCESADOS, a_numero, escribir_csv, final_dir, leer_csv, listar_insumos,
    log_aviso, log_info, mover_a_procesados, raw_dir,
)

PREFIJO  = "psuf"
COLUMNAS = ["anio", "central", "empresa", "tecnologia", "tecnologia_grupo",
            "subsistema", "psuf_mw", "estado", "archivo"]
HISTORIAL = "psuf_historial"      # carpeta y prefijo
COLUMNAS_HISTORIAL = ["anio", "periodo", "fecha_id", "tipo", "version", "horas", "en_uso",
                      "id_unidad", "unidad", "central", "empresa", "tecnologia", "tecnologia_cen",
                      "tecnologia_grupo", "subsistema", "psuf_pre_mw", "psuf_mw", "archivo"]
CLAVE_CALCULO = ["tipo", "periodo", "version"]
PATRONES = ("InformeSUF*.xlsx", "PSuficiencia_*.xlsx")
ARCHIVO_HOMOLOGACION = "Homologación potencia.xlsx"

MENSUAL, RELIQUIDACION = "mensual", "reliquidacion"
ANIO_VENTANA_MENSUAL = 2026       # desde este año el CEN calcula cada mes por separado
HORAS_VENTANA_ANUAL  = 800        # más horas que un mes → la ventana es el año
TOL_DEMANDA_MW       = 1.0        # Σ PSUF definitiva vs demanda de punta del informe

# "v2.1" es la versión 2.1; en "v2_2" el "_2" es una copia (idéntica a la v2 del ZIP).
_VERSION = r"(?:[-_ ]+v(\d+)(?:\.(\d+))?)?"
PATRON_INFORME = re.compile(r"^InformeSUF(\d{2})[-_ ](DEF|PRO)(?:[-_ ](\d{4}))?" + _VERSION, re.I)
PATRON_PSUF    = re.compile(r"^PSuficiencia_(Pre|Def)(\d{2})(\d{2})?" + _VERSION, re.I)

# Tecnologías del formato nuevo → categorías del InformeSUF (las del diccionario).
TECNOLOGIA_CEN = {
    "Parques Eólicos": "Eólicas", "Parques Fotovoltaicos": "Solares",
    "Hidráulica Embalse": "Hidroeléctricas", "Hidráulica Pasada": "Hidroeléctricas",
    "Ciclo Combinado": "Termoeléctricas", "Motores Diésel": "Termoeléctricas",
    "Parque de Motores Diésel": "Termoeléctricas", "Turbina Gas": "Termoeléctricas",
    "Turbina Vapor - Biomasa": "Termoeléctricas", "Turbina Vapor - Carbón": "Termoeléctricas",
    "Turbina Vapor - Termosolar": "Termosolar", "BESS": "BESS",
}
CON_PMGD = {"Eólicas", "Hidroeléctricas", "Solares", "Termoeléctricas"}

SUFIJO_UNIDAD = re.compile(r"\s+(?:\(U\d+\s*-\s*U?\d+\)|(?:CC\d+-)?(?:U|TG|TV|VR)\d+(?:-[A-Z0-9]+)*)$", re.I)


@dataclass(frozen=True)
class Calculo:
    anio: int
    tipo: str        # mensual | reliquidacion
    periodo: int     # AAAAMM (reliquidación sin AAMM: diciembre de su año)
    version: str     # "2.0"

    @property
    def clave(self) -> tuple:
        return self.tipo, self.periodo, self.version


def _orden_version(version: str) -> tuple[int, ...]:
    return tuple(int(x) for x in str(version).split("."))


def identificar(ruta: Path) -> Calculo | None:
    """Cálculo al que corresponde el archivo según su nombre; None si no se reconoce."""
    if m := PATRON_INFORME.match(ruta.name):
        aa, clase, aamm, v, sub = m.groups()
        es_def = clase.upper() == "DEF"
    elif m := PATRON_PSUF.match(ruta.name):
        clase, aa, mm, v, sub = m.groups()
        es_def, aamm = clase.upper() == "DEF", aa + mm if mm else None
    else:
        return None
    anio = 2000 + int(aa)
    if aamm is None:
        if not es_def and anio >= ANIO_VENTANA_MENSUAL:
            return None                       # un mensual sin mes no se puede ponderar
        aamm = f"{aa}12"
    if not 1 <= int(aamm[2:]) <= 12:
        return None
    return Calculo(anio, RELIQUIDACION if es_def else MENSUAL, 200000 + int(aamm),
                   f"{int(v or 0)}.{int(sub or 0)}")


def es_formato_nuevo(nombre: str) -> bool:
    return nombre.lower().startswith("psuficiencia")


def leer_homologacion(carpeta: Path = DICCIONARIOS_DIR) -> dict[str, str]:
    ruta = carpeta / ARCHIVO_HOMOLOGACION
    if not ruta.exists():
        log_aviso(f"No existe {ruta}; tecnologia_grupo quedará vacía.")
        return {}
    df = pd.read_excel(ruta, engine="openpyxl")
    return {str(k).strip(): str(v).strip() for k, v in zip(df["Tec1"], df["Tecnología"]) if pd.notna(k)}


# ── Lectura de informes ───────────────────────────────────────────────────────
def nombre_central(unidad: str) -> str:
    """'HE RALCO U1' → 'HE RALCO'; quita también las marcas [EN_REVISION] y [NO_MOSTRAR]."""
    limpio = " ".join(re.sub(r"\[(?:en_revision|no_mostrar)\]", " ", unidad, flags=re.I).split())
    return SUFIJO_UNIDAD.sub("", limpio) or limpio


def categoria_tecnologia(tec_cen: str, unidad: str) -> str:
    """Categoría del InformeSUF. El formato nuevo no distingue PMGD ni geotermia (la trae como carbón)."""
    if tec_cen not in TECNOLOGIA_CEN:
        return tec_cen
    if unidad.upper().startswith("GEO "):
        return "Geotérmica"
    tec = TECNOLOGIA_CEN[tec_cen]
    if tec in CON_PMGD and re.search(r"\bPMGD?\b", unidad, re.I):
        return f"PMGD {tec}"
    return tec


def _horas_periodo(calculo: Calculo) -> float:
    if calculo.tipo == RELIQUIDACION or calculo.anio < ANIO_VENTANA_MENSUAL:
        return 24.0 * (366 if calendar.isleap(calculo.anio) else 365)
    return 24.0 * calendar.monthrange(calculo.periodo // 100, calculo.periodo % 100)[1]


def _parametros(libro: pd.ExcelFile, nombre: str, calculo: Calculo) -> tuple[float, float]:
    """(horas de la ventana, demanda final total) de la hoja 'Parametros'."""
    df = libro.parse("Parametros")
    p = {str(k).strip(): v for k, v in zip(df.iloc[:, 0], df.iloc[:, 1])}
    periodo = pd.to_datetime(p["Periodo"])
    if calculo.tipo == MENSUAL and periodo.year * 100 + periodo.month != calculo.periodo:
        raise ValueError(f"{nombre}: el nombre indica {calculo.periodo} y la hoja 'Parametros' {periodo:%Y%m}")
    horas = (pd.to_datetime(p["Fecha Final"]) - pd.to_datetime(p["Fecha Inicial"])).total_seconds() / 3600
    if not horas > 0:
        raise ValueError(f"{nombre}: ventana de cálculo inválida en la hoja 'Parametros'")
    return horas, sum(float(v) for k, v in p.items() if k.startswith("Demanda final"))


def leer_informe(ruta: Path, homologacion: dict[str, str]) -> pd.DataFrame:
    """Lee un informe (cualquiera de los formatos) → filas de historial, sin en_uso."""
    calculo = identificar(ruta)
    if calculo is None:
        raise ValueError(f"{ruta.name}: nombre no reconocido")
    demanda = None
    with pd.ExcelFile(ruta, engine="openpyxl") as libro:
        hoja = next((h for h in ("Resumen", "Resultados", "Factores") if h in libro.sheet_names), None)
        if hoja is None:
            raise ValueError(f"{ruta.name}: no tiene hoja Resumen, Resultados ni Factores")
        df = libro.parse(hoja)
        if "Parametros" in libro.sheet_names:
            horas, demanda = _parametros(libro, ruta.name, calculo)
        else:
            horas = _horas_periodo(calculo)

    # Los encabezados cambian entre meses: "Psuf_def [MW]", "psuf_def", "PSUF DEF".
    df.columns = [re.sub(r"\s*\[mw\]$", "", str(c).strip().lower()).replace("_", " ") for c in df.columns]
    nombres = {"unidad": ("nombre unidad generadora", "central"), "empresa": ("nombre empresa", "empresa"),
               "tecnologia": ("tipo tecnologia", "tecnología"), "subsistema": ("subsistema",),
               "psuf": ("psuf", "psuf def")}
    col = {k: next((c for c in ops if c in df.columns), None) for k, ops in nombres.items()}
    if faltan := [" o ".join(nombres[k]) for k, c in col.items() if c is None]:
        raise ValueError(f"{ruta.name}: faltan columnas {faltan} en la hoja '{hoja}'")

    df = df[df[col["psuf"]].notna()]
    sin_central = df[col["unidad"]].isna()
    if sin_central.any():
        log_aviso(f"{ruta.name}: se omiten {int(sin_central.sum())} fila(s) sin central (posible total).")
        df = df[~sin_central]
    psuf = a_numero(df[col["psuf"]])
    if psuf.isna().any():
        malas = df.loc[psuf.isna(), col["unidad"]].astype(str).tolist()
        log_aviso(f"{ruta.name}: se omiten {len(malas)} fila(s) con PSUF no numérica: {malas[:8]}")
        df, psuf = df[psuf.notna()], psuf[psuf.notna()]
    if df.empty:
        raise ValueError(f"{ruta.name}: la hoja '{hoja}' no tiene PSUF")

    def texto(c: str) -> pd.Series:
        return df[c].fillna("").astype("str").str.strip()

    col_id = next((c for c in ("potencia id", "id") if c in df.columns), None)
    out = pd.DataFrame({
        "anio": calculo.anio, "periodo": calculo.periodo, "fecha_id": calculo.periodo * 100 + 1,
        "tipo": calculo.tipo, "version": calculo.version, "horas": horas,
        "id_unidad": texto(col_id) if col_id else "",
        "unidad": texto(col["unidad"]), "empresa": texto(col["empresa"]),
        "tecnologia_cen": texto(col["tecnologia"]),
        "subsistema": a_numero(df[col["subsistema"]]).astype("Int64"),
        "psuf_pre_mw": a_numero(df["psuf pre"]) if "psuf pre" in df.columns else float("nan"),
        "psuf_mw": psuf, "archivo": ruta.name,
    })
    out["central"] = out["unidad"].map(nombre_central)
    out["tecnologia"] = [categoria_tecnologia(t, u) for t, u in zip(out["tecnologia_cen"], out["unidad"])]
    out["tecnologia_grupo"] = out["tecnologia"].map(homologacion)
    sin_grupo = sorted(out.loc[out["tecnologia_grupo"].isna(), "tecnologia"].unique())
    if sin_grupo and homologacion:
        log_aviso(f"{ruta.name}: tecnologías sin homologar {sin_grupo}. "
                  f"Agrégalas a raw/diccionarios/{ARCHIVO_HOMOLOGACION}.")
    total = out["psuf_mw"].sum()
    if demanda and abs(total - demanda) > TOL_DEMANDA_MW:
        log_aviso(f"{ruta.name}: la PSUF suma {total:,.1f} MW y la demanda del informe es {demanda:,.1f} MW.")
    log_info(f"Suficiencia: {ruta.name} ({calculo.tipo} {calculo.periodo} v{calculo.version}, "
             f"{len(out):,} unidades, {total:,.1f} MW)")
    return out


# ── Historial y valor vigente ─────────────────────────────────────────────────
def leer_historial(ruta: Path) -> pd.DataFrame:
    df = leer_csv(ruta, dtype={"version": "str", "id_unidad": "str"})
    df["id_unidad"] = df["id_unidad"].fillna("")
    return df.astype({"subsistema": "Int64"})


def calculos_en_uso(historial: pd.DataFrame) -> list[tuple]:
    """Claves (tipo, periodo, versión) de los cálculos de un año que forman el valor vigente."""
    calculos = historial[CLAVE_CALCULO + ["horas", "archivo"]].drop_duplicates(CLAVE_CALCULO)
    ultimo: dict[tuple, tuple] = {}     # (tipo, periodo) → (versión, horas, prioridad)
    for tipo, periodo, version, horas, archivo in calculos.itertuples(index=False):
        prioridad = (tipo == MENSUAL and es_formato_nuevo(archivo), _orden_version(version))
        previa = ultimo.get((tipo, periodo))
        if previa is None or prioridad > previa[2]:
            ultimo[tipo, periodo] = (version, horas, prioridad)
    for tipo in (RELIQUIDACION, MENSUAL):
        periodos = sorted(p for t, p in ultimo if t == tipo)
        if not periodos:
            continue
        if tipo == RELIQUIDACION or ultimo[tipo, periodos[-1]][1] > HORAS_VENTANA_ANUAL:
            periodos = periodos[-1:]
        else:
            periodos = [p for p in periodos if ultimo[tipo, p][1] <= HORAS_VENTANA_ANUAL]
        return [(tipo, p, ultimo[tipo, p][0]) for p in periodos]
    return []


def _marcar_en_uso(historial: pd.DataFrame) -> pd.DataFrame:
    claves = set(calculos_en_uso(historial))
    return historial.assign(en_uso=[int(c in claves) for c in
                                    historial[CLAVE_CALCULO].itertuples(index=False, name=None)])


def _normalizar(texto: str) -> str:
    return unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode().upper()


def calcular_vigente(historial: pd.DataFrame) -> pd.DataFrame:
    """Historial de un año → una fila por central (ver criterio al inicio del archivo)."""
    df = _marcar_en_uso(historial)
    df = df[df["en_uso"] == 1].sort_values("periodo", kind="stable")
    meses = df.drop_duplicates("periodo")
    acumulado = meses["horas"].iloc[0] <= HORAS_VENTANA_ANUAL
    horas_total = meses["horas"].sum()
    df = df.assign(aporte=df["psuf_mw"] * (df["horas"] / horas_total) if len(meses) > 1 else df["psuf_mw"])

    # 1) Por unidad, con los datos del último mes (así un cambio de nombre no la divide).
    #    El CEN repite algún ID en centrales distintas: ahí se distingue también por nombre.
    unidad = df["id_unidad"].where(df["id_unidad"] != "", df["unidad"])
    repetido = df.assign(u=unidad).duplicated(["periodo", "u", "tecnologia"], keep=False)
    ambiguas = unidad.isin(set(unidad[repetido]))
    df["_u"] = unidad + ("|" + df["unidad"]).where(ambiguas, "")
    por_unidad = df.groupby(["_u", "tecnologia"], sort=False, dropna=False).agg(
        id_unidad=("id_unidad", "last"), central=("central", "last"), empresa=("empresa", "last"),
        tecnologia_grupo=("tecnologia_grupo", "last"), subsistema=("subsistema", "last"),
        psuf_mw=("aporte", "sum")).reset_index()

    # 2) Por central.
    por_unidad["_id"] = por_unidad["id_unidad"].str.extract(r"^(\d{5})-", expand=False)
    sin_id = por_unidad["_id"].isna()         # informes sin ID: una fila por central, como vienen
    por_unidad.loc[sin_id, "_id"] = [f"fila{i}" for i in por_unidad.index[sin_id]]
    por_unidad["_n"] = por_unidad["central"].map(_normalizar)
    out = por_unidad.groupby(["_id", "_n", "tecnologia", "subsistema"], sort=False, dropna=False).agg(
        central=("central", "last"), empresa=("empresa", "last"),
        tecnologia_grupo=("tecnologia_grupo", "last"), psuf_mw=("psuf_mw", "sum")).reset_index()

    out["anio"] = int(historial["anio"].iloc[0])
    if acumulado:
        ini, fin = int(meses["periodo"].iloc[0]), int(meses["periodo"].iloc[-1])
        out["estado"], out["archivo"] = "acumulado", f"Acumulado {ini} a {fin} ({len(meses)} meses)"
    else:
        out["estado"] = "def" if meses["tipo"].iloc[0] == RELIQUIDACION else "pre"
        out["archivo"] = meses["archivo"].iloc[0]
    return out[COLUMNAS]


def procesar_psuf(archivos: list[Path], carpeta_final: Path,
                  carpeta_diccionarios: Path = DICCIONARIOS_DIR,
                  opcionales: frozenset[Path] = frozenset()) -> list[Path]:
    """
    Agrega los informes al historial y recalcula el valor vigente de sus años.
    Si uno de los `opcionales` no se puede leer, se avisa y se sigue sin él.
    """
    con_nuevo = _periodos_formato_nuevo(carpeta_final.parent / HISTORIAL) | {
        c.periodo for a in archivos if es_formato_nuevo(a.name) and (c := identificar(a)) and c.tipo == MENSUAL}
    por_calculo: dict[tuple, tuple[Calculo, Path]] = {}
    for a in archivos:
        calculo = identificar(a)
        if calculo is None:
            log_aviso(f"{a.name}: nombre no reconocido (se espera InformeSUFAA_DEF|PRO_AAMM_vN "
                      f"o PSuficiencia_PreAAMM_vN); se ignora.")
            continue
        if calculo.tipo == MENSUAL and calculo.periodo in con_nuevo and not es_formato_nuevo(a.name):
            log_info(f"Suficiencia: se omite {a.name}; para {calculo.periodo} se usa PSuficiencia.")
            continue
        por_calculo[calculo.clave] = (calculo, a)
    if not por_calculo:
        return []

    homologacion = leer_homologacion(carpeta_diccionarios)
    nuevos: dict[int, list[pd.DataFrame]] = {}
    for calculo, ruta in por_calculo.values():
        try:
            informe = leer_informe(ruta, homologacion)
        except Exception as e:
            if ruta not in opcionales:
                raise
            log_aviso(f"{ruta.name} (de procesados/) no se pudo leer y se omite: {e}")
            continue
        nuevos.setdefault(calculo.anio, []).append(informe)

    escritas = []
    for anio, partes in sorted(nuevos.items()):
        ruta_h = carpeta_final.parent / HISTORIAL / f"{HISTORIAL}_{anio}.csv"
        hist = pd.concat(partes, ignore_index=True)
        if ruta_h.exists():
            previo = leer_historial(ruta_h)
            claves = set(hist[CLAVE_CALCULO].itertuples(index=False, name=None))
            conservar = [c not in claves for c in previo[CLAVE_CALCULO].itertuples(index=False, name=None)]
            hist = pd.concat([previo[conservar], hist], ignore_index=True)
        hist = _marcar_en_uso(hist)
        hist = hist.assign(_v=hist["version"].map(_orden_version)).sort_values(
            ["tipo", "periodo", "_v"], kind="stable")
        escribir_csv(hist[COLUMNAS_HISTORIAL], ruta_h)
        log_info(f"Escrito final/{HISTORIAL}/{ruta_h.name}")

        destino = carpeta_final / f"{PREFIJO}_{anio}.csv"
        if vigente_protegido(destino, hist):
            log_aviso(f"Suficiencia {anio}: se conserva el valor definitivo ya cargado, que no está en el "
                      f"historial. Vuelve a cargar su InformeSUF…_DEF para incorporarlo.")
            continue
        escribir_csv(calcular_vigente(hist), destino)
        log_info(f"Escrito final/{PREFIJO}/{destino.name}")
        escritas.append(destino)
    return escritas


def vigente_protegido(ruta_vigente: Path, historial: pd.DataFrame) -> bool:
    """Hay un definitivo cargado antes de existir el historial: no se reemplaza con mensuales."""
    if not ruta_vigente.exists() or (historial["tipo"] == RELIQUIDACION).any():
        return False
    return bool((leer_csv(ruta_vigente, usecols=["estado"])["estado"] == "def").any())


def _claves_historial(carpeta: Path) -> set[tuple]:
    claves: set[tuple] = set()
    for ruta in carpeta.glob(f"{HISTORIAL}_*.csv"):
        claves |= set(leer_historial(ruta)[CLAVE_CALCULO].itertuples(index=False, name=None))
    return claves


def _periodos_formato_nuevo(carpeta: Path) -> set[int]:
    periodos: set[int] = set()
    for ruta in carpeta.glob(f"{HISTORIAL}_*.csv"):
        h = leer_historial(ruta)
        periodos |= {int(p) for p, t, a in h[["periodo", "tipo", "archivo"]].drop_duplicates().itertuples(index=False)
                     if t == MENSUAL and es_formato_nuevo(a)}
    return periodos


def preparar_psuf(base: Path | None = None, mover: bool = True) -> list[Path]:
    """
    Etapa del pipeline: raw/psuf → final/psuf_historial/ y final/psuf/.
    Solo se reescriben los años con informes nuevos en raw/psuf; los demás no se tocan.
    En esos años también se incorporan los informes de procesados/ que aún no estén en el
    historial (los cargados antes de que existiera).
    """
    carpeta = raw_dir("psuf", base)
    archivos = listar_insumos(carpeta, PATRONES)
    nuevos = [a for a in archivos if identificar(a)]
    for a in set(archivos) - set(nuevos):
        log_aviso(f"{a.name}: nombre no reconocido; queda en raw/psuf sin procesar.")
    if not nuevos:
        log_info("Suficiencia: no hay informes nuevos en raw/psuf.")
        return []
    anios = {identificar(a).anio for a in nuevos}
    ya = _claves_historial(final_dir(HISTORIAL, base))
    antiguos = [a for a in listar_insumos(carpeta / PROCESADOS, PATRONES)
                if (c := identificar(a)) and c.anio in anios and c.clave not in ya]
    dicc = (base / "raw" / "diccionarios") if base else DICCIONARIOS_DIR
    procesar_psuf(antiguos + nuevos, final_dir("psuf", base), dicc,   # los de raw/psuf tienen prioridad
                  opcionales=frozenset(antiguos))
    if mover:
        mover_a_procesados(nuevos)
    return nuevos
