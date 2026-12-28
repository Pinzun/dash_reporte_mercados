---
clase: aplicación
segmento: mercado
estado: activo
organismo: MEN
tecnologia: Python, Power BI
tags:
  - mercado_electrico
---

# 📊 Dashboard de Mercados Eléctricos

Dashboard de actualización semiautomática con variables del mercado eléctrico chileno, en 4 pestañas:

- **Energía:** inyecciones y retiros (libre/regulado) por empresa — *Nivel de contratación* del CEN, desde 2019.
- **Potencia:** pagos de potencia de suficiencia por empresa y potencia de suficiencia por central, desde 2021.
- **SSCC:** pagos y cobros de Servicios Complementarios por empresa y concepto, desde 2021.
- **Costos Marginales:** costo marginal real horario por barra, desde 2024.

La descarga y el procesamiento pesado (≈ 1 millón de filas de CMg por mes) se hacen en **Python**. **Power BI** solo lee CSV ya procesados y validados.

---

## Contenido

1. [Cómo funciona](#1-cómo-funciona)
2. [Estructura de carpetas](#2-estructura-de-carpetas)
3. [Instalación (una vez por PC)](#3-instalación-una-vez-por-pc)
4. [Actualización mensual](#4-actualización-mensual)
5. [Fuentes y criterios de cálculo](#5-fuentes-y-criterios-de-cálculo)
6. [Validación automática y respaldo](#6-validación-automática-y-respaldo)
7. [Modelo Power BI](#7-modelo-power-bi)
8. [Pruebas automáticas (para quien modifique el código)](#8-pruebas-automáticas-para-quien-modifique-el-código)
9. [Solución de problemas](#9-solución-de-problemas)
10. [Limitaciones y problemas conocidos](#10-limitaciones-y-problemas-conocidos)
11. [Historial de cambios](#11-historial-de-cambios)

---

## 1. Cómo funciona

```
 FUENTES                                PYTHON (main.py)                          POWER BI (.pbip)
 ───────                                ────────────────                          ────────────────
 PLABACOM (S3 del CEN) ─┐  1. Descarga → data/raw/<fuente>/
   03 Bases de Datos    │     (solo el archivo necesario de cada ZIP)
   Balance_Psuf         │  2. Proceso  → data/final/<fuente>/<fuente>_AAAA.csv ──► RutaDatos
   Balance_SSCC         │  3. Validación (16 controles)                            (C:\DashboardMercados\data\final)
 coordinador.cl ────────┤     └─ si falla: data/final se restaura
   Nivel de contratación│  4. Insumos cargados → data/raw/<fuente>/procesados/
 Reliquidación (manual) ┘
```

Una actualización consiste en: doble clic en `actualizar dashboard mercados.bat`, indicar mes y año, revisar que termine en **verde** y refrescar Power BI. El refresh de Power BI Service se hace a mano.

---

## 2. Estructura de carpetas

```
Reporte de Mercados/
├── reporte_mercados.pbip                   ← archivo Power BI que se usa
├── reporte_mercados.SemanticModel/            (modelo del .pbip, en texto)
├── reporte_mercados.Report/                   (visuales del .pbip)
├── reporte_mercados_old.pbix               ← OBSOLETO (rutas fijas a otro PC), no usar
│
└── dash_reporte_mercados/                  ← repositorio git
    ├── actualizar dashboard mercados.bat   ← actualización mensual (doble clic)
    ├── crear_ruta_dashboard.bat            ← configuración de Power BI, una vez por PC
    ├── main.py                             ← orquesta todo el proceso
    ├── requirements.txt / requirements-dev.txt
    ├── scripts/
    │   ├── comun.py                        rutas, fecha_id, escritura por año con mezcla por mes
    │   ├── prepara_cmg.py                  CMg 15 min → promedio horario por barra
    │   ├── prepara_cp_potencia.py          cuadros de pago de potencia (mensual y anual)
    │   ├── prepara_psuf.py                 potencia de suficiencia: historial y valor vigente
    │   ├── prepara_sscc.py                 cuadro de pagos SSCC
    │   ├── prepara_nivel_contratacion.py   inyecciones y retiros por empresa
    │   ├── validar_salidas.py              controles V01–V16, respaldo y restauración
    │   ├── carga_historica.py              construyó data/final desde data/processed (una vez)
    │   └── scraper/
    │       ├── descargador.py              URLs de PLABACOM y coordinador.cl, versiones def/pre
    │       ├── extractor.py                lectura de ZIPs por HTTP Range y reglas de extracción
    │       ├── browser_session.py          Chrome/Edge si coordinador.cl responde 403
    │       └── utils.py
    ├── tests/                              pruebas automáticas (ver sección 8)
    └── data/                               (no versionado en git)
        ├── raw/                            ENTRADAS
        │   ├── cmg/                        cmgAAMM_15min_formateado.csv
        │   ├── cp_potencia/                BPre Cuadro de Pago_mmmAA_*.xlsm, CP_Potencia_AA_def.xlsm
        │   ├── psuf/                       PSuficiencia_PreAAMM_*.xlsx, InformeSUFAA_{DEF|PRO}_*.xlsx
        │   ├── sscc/                       1_CUADROS_PAGO_SSCC_AAMM_def.xlsm
        │   ├── nivel_contratacion/         Nivel-de-Contratacion-AAMM-vN.xlsx
        │   ├── <fuente>/procesados/        insumos ya cargados (archivo)
        │   └── diccionarios/               Homologación potencia.xlsx
        ├── final/                          SALIDAS (lo que lee Power BI)
        │   ├── cmg/cmg_horario_AAAA.csv
        │   ├── cp_potencia/cp_potencia_AAAA.csv
        │   ├── psuf/psuf_AAAA.csv                     valor vigente por central
        │   ├── psuf_historial/psuf_historial_AAAA.csv todos los cálculos por unidad
        │   ├── sscc/sscc_AAAA.csv
        │   ├── nivel_contratacion/nivel_contratacion_AAAA.csv
        │   └── _resumen_validacion.json    meses y filas de la última corrida válida
        ├── descargados/                    ZIPs completos (solo si el servidor no acepta Range; se borran)
        ├── processed/                      ANTIGUO: lo que leía Power BI hasta oct-2026 (solo consulta)
        └── _respaldo_AAAA-MM-DD/           respaldos manuales (ej. del .pbip antes de un cambio)
```

---

## 3. Instalación (una vez por PC)

### 3.1 Python de Windows

El `.bat` usa el `python` **de Windows**. Las librerías instaladas en WSL (Linux) no le sirven.

Desde **cmd o PowerShell de Windows**, en la carpeta `dash_reporte_mercados`:

```
python -m pip install --user -r requirements.txt
python -c "import pandas, openpyxl, requests, selenium, webdriver_manager; print('OK', pandas.__version__)"
```

- `requirements.txt` tiene las versiones probadas (Python 3.12, pandas 3.0). En un PC que ya tiene pandas instalado conviene instalar solo lo que falte (`requests`, `selenium`, `webdriver-manager`), para no cambiar su versión de pandas.
- Si falta una librería, `main.py` se detiene al inicio y muestra el comando exacto para instalarla.
- El scraper usa Chrome o Edge solo si coordinador.cl bloquea la descarga directa (403).

### 3.2 Ruta común para Power BI

Power BI lee siempre `C:\DashboardMercados\data\final`. Como la carpeta de OneDrive cambia según el usuario, en cada PC se crea un acceso (junction) a la carpeta real:

1. Doble clic en `crear_ruta_dashboard.bat`. No requiere administrador.
2. Debe terminar con `[OK] Listo. Power BI encontrara los datos en C:\DashboardMercados\data\final`.

Si la carpeta de OneDrive cambia de lugar, se vuelve a ejecutar. Borrar `C:\DashboardMercados` solo borra el acceso, no los datos.

### 3.3 OneDrive

En `data\raw` y `data\final`, usar *clic derecho → Mantener siempre en este dispositivo*. Los CSV de CMg pesan ≈ 600 MB por año.

---

## 4. Actualización mensual

### 4.1 Archivos de entrada

Se descargan solos, salvo las reliquidaciones anuales de potencia:

| Pestaña | Qué | Fuente | Llega a | Cómo |
|---|---|---|---|---|
| Costos Marginales | `cmgAAMM_15min_formateado.csv` | PLABACOM `AAAA/MM_Mes/Energia/Definitivo/v_1/03 Bases de Datos_AAMM_BD01.zip` | `raw\cmg\` | Automático |
| Potencia | `BPre Cuadro de Pago_mmmAA_v5_{def\|pre}.xlsm` | PLABACOM `…/Potencia/{Definitivo\|Preliminar}/v_N/Balance_Psuf_AAMM_{def\|pre}.zip` | `raw\cp_potencia\` | Automático (definitivo si existe; si no, preliminar) |
| Potencia | `CP_Potencia_AA_def.xlsm` (reliquidación anual) | CEN, cuando publica el balance anual definitivo | `raw\cp_potencia\` | **Manual**, una vez al año |
| Potencia | `PSuficiencia_PreAAMM_vN.xlsx` (hasta 2509: `InformeSUFAA_PRO_AAMM_vN.xlsx`) | PLABACOM, mismo ZIP `Balance_Psuf`, carpeta `2.1. Potencia de suficiencia` | `raw\psuf\` | Automático |
| Potencia | `InformeSUFAA_DEF_….xlsx` (reliquidación anual) | [coordinador.cl → Potencia de suficiencia](https://www.coordinador.cl/mercados/documentos/potencia-de-suficiencia/) | `raw\psuf\` | **Manual**, con cada reliquidación |
| SSCC | `1_CUADROS_PAGO_SSCC_AAMM_def.xlsm` | PLABACOM `…/SSCC/Definitivo/v_N/Balance_SSCC_AAAA_mmm_def.zip` | `raw\sscc\` | Automático |
| Energía | `Nivel-de-Contratacion-AAMM-vN.xlsx` | coordinador.cl `wp-content/uploads/<mes siguiente>/` | `raw\nivel_contratacion\` | Automático (versión más alta) |

Cada fuente se publica con distinto desfase: no es obligatorio que lleguen todas. El proceso solo reemplaza los meses que vienen en los archivos nuevos y conserva el resto. Lo que no se encuentra se informa como `[AVISO]` al final.

### 4.2 Ejecutar

1. Doble clic en `actualizar dashboard mercados.bat`, ingresar mes y año, y presionar ENTER.
2. Al final aparece **"ETAPA 3 — VALIDACIÓN"**:
   - **Verde, 0 errores** → refrescar Power BI. Los `[AVISO]` son informativos.
   - **Rojo, algún `[ERROR]`** → `data\final` ya se restauró solo a como estaba y los insumos quedaron en `data\raw`. **No refrescar Power BI**; revisar el error (sección 9).

Otros modos (desde cmd, en la carpeta del proyecto):

```
python main.py --anio 2026 --mes 9                  # descarga + proceso (lo que hace el .bat)
python main.py --anio 2026 --mes 9 --solo-descargar
python main.py --solo-procesar                      # procesa lo que haya en data\raw (ej. un InformeSUF nuevo)
python -m scripts.validar_salidas                   # solo los controles
python -m scripts.scraper.descargador sscc --anio 2026 --mes 9   # una fuente (te, psuf, sscc, nc)
python -m scripts.scraper.descargador psuf-informes --desde 2026-01 --hasta 2026-11   # solo suficiencia, varios meses
```

### 4.3 Después de actualizar

Abrir `reporte_mercados.pbip` → *Actualizar* → publicar en Power BI Service. Revisión rápida:

| Revisar | Esperado |
|---|---|
| El refresco | Sin errores en las 6 tablas |
| Último mes por fuente | La tarjeta "Última Actualización" de cada página = "Último período por fuente" de la validación |
| Potencia | La medida `Estado pago PF` dice si el período es definitivo o preliminar |

---

## 5. Fuentes y criterios de cálculo

Hasta oct-2026 estos criterios se aplicaban en Power Query; ahora están en Python y dan los mismos valores (verificado mes a mes en la migración, ver 11).

### 5.1 Costos marginales — `prepara_cmg.py`

- **Valor:** promedio simple de los 4 cuartos de hora de cada hora y barra (USD/MWh).
- **Barra:** `nombre_barra_cmg` (o `BARRA` en archivos antiguos), ej. `A.BLANCAS_____013`.
- **Formatos del CEN reconocidos:** 2408–2411 (`CMg[mills/kWh]`, equivalente a USD/MWh), 2412–2507 (`BARRA`, `CMg[USD/MWh]`) y 2508 en adelante (`nombre_barra_cmg`). Si el CSV viene comprimido dentro del ZIP (ej. 2607), se extrae también.
- **Horas:** 1–24; el día que empieza el horario de verano tiene 23 y el que termina 25 (control V07).
- **Salida:** `fecha, fecha_id, hora, barra, cmg_usd_mwh`.

### 5.2 Cuadros de pago de potencia — `prepara_cp_potencia.py`

Hay dos tipos de archivo y **no significan lo mismo**:

| Archivo | Columna del Excel | Significado | Columna de salida |
|---|---|---|---|
| Mensual `BPre Cuadro de Pago_…` (hoja `01. CUADRO DE PAGOS …`) | `Pago de PF Def ($)` | Pago del balance mensual (pese al nombre) | `pago_pf_pre` |
| Anual `CP_Potencia_AA_def.xlsm` (hoja `03. CUADRO DE PAGOS`) | `Suma de Pago PF ($)` | Lo que se pagó cada mes | `pago_pf_pre` |
| | `Pago de PF Def ($)` | Valor reliquidado | `pago_pf_def` |
| | `Reliquidación ($)` | Diferencia | `reliquidacion` |

- `estado = def` (reliquidación anual) o `pre` (balance mensual). Un mes `def` **no se reemplaza** con un `pre` que llegue después.
- Entre mensuales del mismo mes, el del ZIP definitivo (`_def`) gana al preliminar.
- El mes se toma de la celda junto a "Mes" de la hoja; si no coincide con el nombre del archivo, se avisa.
- Verificado: el `pago_pf_pre` mensual de ene-25 coincide con la `Suma de Pago PF` del anual (diferencias de 0–14 $ por redondeo).
- Un año sin reliquidación publicada (hoy 2026) solo tiene `pre`; el formato anual no se puede reconstruir antes de que el CEN lo publique.

### 5.3 Potencia de suficiencia — `prepara_psuf.py`

Hay tres cálculos del CEN y **no se combinan igual**:

| Cálculo | Archivo | Ventana | Tratamiento |
|---|---|---|---|
| Mensual hasta 2025 | `InformeSUF25_PRO_AAMM` (hasta 2509), `PSuficiencia_PreAAMM` (2510–2512) | Año completo | El último reemplaza a los anteriores |
| Mensual desde 2026 | `PSuficiencia_PreAAMM` | Solo el mes | Se acumulan ponderados por horas |
| Reliquidación anual | `InformeSUFAA_DEF…` | Año completo | Reemplaza a los mensuales; la versión más alta gana |

- **Valor vigente** (`psuf_AAAA.csv`, lo que lee Power BI; una fila por central): reliquidación (`estado = def`); si no hay, último mensual de ventana anual (`pre`); si no, acumulado (`acumulado`) = `Σ(PSUF_mes × horas_mes) / Σ horas_mes`, con 0 MW en los meses en que la unidad no aparece.
- El acumulado es una **estimación**: la reliquidación recalcula con demandas máximas y disponibilidades reales. Los MW de distintos meses no se suman.
- **Historial** (`psuf_historial_AAAA.csv`): todos los cálculos por unidad, con `tipo`, `periodo`, `version` y `horas`. Para una serie mensual filtrar `en_uso = 1`; si no, se suman dos versiones del mismo mes.
- Si un mes tiene `PSuficiencia` e `InformeSUF`, se usa `PSuficiencia` aunque el otro tenga una versión mayor: los nombres y tecnologías difieren y mezclarlos dividiría centrales. En `v2_2`, el `_2` se trata como copia de la v2.
- Versión 1 = balance preliminar; versión 2 = definitivo.
- **Central:** se agrupan las unidades con igual ID (5 primeros dígitos), tecnología, subsistema y nombre sin el sufijo de unidad (`HE RALCO U1` y `U2` → `HE RALCO`).
- **Tecnología:** las del formato nuevo se llevan a las categorías del `InformeSUF` (`Parques Fotovoltaicos` → `Solares`); PMGD se reconoce por el nombre, y Cerro Pabellón se corrige a `Geotérmica` (el CEN la trae como "Turbina Vapor - Carbón"). La original queda en `tecnologia_cen`.
- `tecnologia_grupo` = homologación con `raw\diccionarios\Homologación potencia.xlsx` (`Tec1` → `Tecnología`). Las tecnologías nuevas se avisan (V13).
- **Columna de PSUF:** `PSUF`, `PSUF DEF` o `Psuf_def`. Verificado: `PSuficiencia_Pre2606` suma lo mismo que `InformeSUF26_PRO_2606` (11.872,8 MW).
- **Informes cargados antes de existir el historial:** los años sin informes nuevos en `raw\psuf` no se tocan (su CSV queda como está, sin historial). En los años que sí reciben informes, los de `raw\psuf\procesados` se incorporan solos. Para rehacer años cerrados desde `data\processed` (opcional; los reescribe agrupados por central): `python -m scripts.carga_historica --solo psuf`. Un definitivo sin historial no se reemplaza con mensuales.

### 5.4 Cuadros de pago SSCC — `prepara_sscc.py`

- Hoja `01.SSCC_Recurso_Técnico`: filas con valor en la columna E (PAGA). B = Concepto, C = Empresa, D = RECIBE, E = PAGA, F = SEN (Balance).
- `Paga = -|PAGA|` (siempre negativa). Formato largo: `procedimiento ∈ {Paga, Recibe, Balance}`; se omiten vacíos.
- Mes desde el nombre (`SSCC_AAMM`); se compara con la celda D1.
- `estado = pre` si el nombre dice `_pre`; si no `def` (`_def`, `_Definitivo`, `_R01D` = recálculo definitivo). Un mes `def` no se reemplaza con `pre`.
- La descarga automática solo toma el **definitivo**, como el dashboard hasta ahora.

### 5.5 Nivel de contratación — `prepara_nivel_contratacion.py`

- Hoja `CONTRATACIÓN`. Cada archivo trae **todo el historial** (desde 2019-03): se usa el de `AAMM` más reciente.
- `tipo`: `Físico` (columnas [kWh]) o `Valorizado` ([CLP]). `accion`: `Inyeccion`, `Retiro Libre`, `Retiro Regulado`, `Retiro Total`.
- Retiros siempre negativos (`-|valor|`); la inyección conserva su signo. Los % de nivel de contratación no se cargan.
- El archivo de un mes se publica en la carpeta del mes siguiente (`/2026/07/Nivel-de-Contratacion-2606-v2.xlsx`).

### 5.6 Descarga — `scraper/`

- PLABACOM no permite listar carpetas, pero sí leer archivos por rangos (HTTP Range). `extractor.py` lee el índice del ZIP y baja solo el archivo buscado: CMg ≈ 65 MB de un ZIP de 2,5 GB; SSCC 7 MB de 800 MB. Si el servidor no acepta Range, baja el ZIP completo a `data\descargados` y lo borra al terminar.
- Se busca **solo el mes pedido**: si no está publicado, se avisa (no se usa otro mes).
- Versiones: Definitivo `v_5 → v_1`, luego Preliminar `v_5 → v_1` (potencia); SSCC solo Definitivo.

---

## 6. Validación automática y respaldo

### 6.1 Respaldo y restauración

- Antes de procesar, `main.py` copia `data\final` a `%TEMP%\dash_mercados_respaldo_*` (carpeta local, fuera de OneDrive, por bloqueos WinError 5).
- Si el procesamiento falla, se interrumpe (Ctrl+C) o la validación encuentra un `[ERROR]`, **`data\final` se restaura** y los insumos **quedan en `data\raw`** para corregir y volver a correr. El `.bat` termina en rojo.
- Si todo sale bien, los insumos pasan a `data\raw\<fuente>\procesados\` y el respaldo se borra.
- Para desactivar la restauración ante errores de validación: `RESTAURAR_SI_FALLA_VALIDACION = False` en `main.py`.

### 6.2 Controles (`scripts/validar_salidas.py`)

Corren al final de cada actualización (≈ 25 s). También se pueden correr solos: `python -m scripts.validar_salidas`.

| ID | Control | Tipo |
|---|---|---|
| V01 | Solo archivos `<prefijo>_AAAA.csv` en cada carpeta de `data\final` | ERROR |
| V02 | Columnas esperadas en cada salida | ERROR |
| V03 | Cada fila en el archivo de su año; `fecha_id` coincide con `fecha` | ERROR |
| V04 | Sin meses futuros | ERROR |
| V05 | Meses faltantes entre el primero y el último de cada fuente | aviso |
| V06 | CMg sin claves (fecha, hora, barra) repetidas ni valores vacíos | ERROR |
| V07 | CMg: meses con días faltantes; días con horas distintas de 23/24/25 | aviso |
| V08 | CMg fuera de [0, 1000] USD/MWh | aviso |
| V09 | Potencia: el pago vigente (def si existe, si no pre) suma ≈ 0 cada mes | ERROR |
| V10 | Potencia: un estado por mes; `def` con `pago_pf_def` y `pre` sin él | ERROR |
| V11 | SSCC: Paga ≤ 0, Recibe ≥ 0 y Balance mensual ≈ 0 (±1.000 $) | ERROR |
| V12 | Nivel de contratación: retiros ≤ 0 (ERROR); Retiro Total = Libre + Regulado (aviso) | ERROR / aviso |
| V13 | Suficiencia: PSUF ≥ 0 (ERROR); tecnologías sin homologar (aviso) | ERROR / aviso |
| V14 | Ninguna fuente pierde meses ni más de 5% de filas por año respecto de la última corrida válida | ERROR |
| V15 | Fuentes mensuales con más de 3 meses de atraso respecto de la más al día | aviso |
| V16 | Suficiencia: el valor vigente coincide con el historial (ERROR); meses faltantes o solo preliminares en el acumulado (aviso) | ERROR / aviso |

V14 no revisa la cantidad de filas de `psuf` (cambia al agrupar unidades o reliquidar); la cubren V16 y su historial. V14 es la red de seguridad general: la referencia se guarda en `data\final\_resumen_validacion.json` y solo se actualiza cuando la corrida es válida. Los umbrales están al inicio de `validar_salidas.py`.

Las claves repetidas de Potencia, SSCC y Nivel de contratación **no** son error: vienen así del CEN (empresas con dos filas en el cuadro anual, varios ID por empresa y concepto en SSCC) y las sumas las incluyen igual que antes.

---

## 7. Modelo Power BI

- **Archivo:** `reporte_mercados.pbip`. El `.pbix` está obsoleto (rutas fijas a `C:\Users\reportes\…`).
- **Parámetro `RutaDatos`** = `C:\DashboardMercados\data\final` (ver 3.2). Para cambiarlo: *Transformar datos → Administrar parámetros*. No guardar el archivo con una ruta personal.
- **Función `LeerFinal(carpeta)`:** combina los CSV de `RutaDatos\<carpeta>` (UTF-8, coma, punto decimal). Las fechas se leen con `Date.FromText(_, [Format="yyyy-MM-dd"])` y los números con cultura `en-US`, para no depender de la configuración regional del PC.
- **Antes de cada cambio** al `.pbip`: respaldo en `data\_respaldo_AAAA-MM-DD\pbip_antes_<tema>`.

| Tabla | Origen | Notas |
|---|---|---|
| `Costos marginales` | `cmg` | `Fecha, fecha_id, HORA, BARRA, CMg[USD/MWh]`. Medidas `CMg solar` (horas 9–19), `CMg no solar` (1–8 y 20–24) y `Spread` = promedio de \|no solar − solar\| por día y barra |
| `Cuadros de pago potencia` | `cp_potencia` | `Pago de PF Def ($)` = **pago vigente** (reliquidado si el mes es `def`; si no, el del balance mensual). Además `Pago PF pre ($)`, `Pago PF def ($)`, `Reliquidación ($)`, `Estado` y la medida `Estado pago PF` |
| `Potencia de suficiencia` | `psuf` | `Año, CENTRAL, EMPRESA, TECNOLOGÍA, Tecnología2` (homologada)`, SUBSISTEMA, PSUF, Estado, Archivo`. Sin relación con el calendario (se filtra por `Año`) |
| `Cuadros de pago SSCC` | `sscc` | `Fecha, fecha_id, Empresa, Concepto, Procedimiento, Valor [$], Valor [M$], Estado` |
| `Nivel de contratacion` | `nivel_contratacion` | `Fecha, fecha_id, Empresa, Tipo, Accion, Valor`; columna calculada `Valor2` (millones) |
| `Calendario` | generado en Power Query | 2019-01-01 a fin del año en curso. `fecha, fecha_id, Año, MesNum, Mes` (en minúscula, ordenado por `MesNum`)`, Día` |

**Relaciones:** `fecha_id` de `Costos marginales`, `Cuadros de pago potencia`, `Cuadros de pago SSCC` y `Nivel de contratacion` → `Calendario[fecha_id]` (muchos a uno). La fecha/hora automática está desactivada: para un gráfico o segmentador nuevo usar `Calendario[Año]`, `[Mes]` o `[Día]`, no la jerarquía de `Fecha`. Con relaciones por fecha-hora, el día del cambio de horario de Chile puede quedar como "(En blanco)".

---

## 8. Pruebas automáticas (para quien modifique el código)

No se usan en la actualización mensual. Verifican que el código siga funcionando después de un cambio. Usan archivos sintéticos (mismo diseño que los del CEN, valores inventados) en carpetas temporales, no tocan `data\` y prueban el scraper sin red.

```
python -m pip install --user -r requirements-dev.txt     (solo la primera vez)
python -m pytest tests/
```

Resultado esperado: `96 passed` en unos segundos.

| Archivo | IDs | Qué prueba |
|---|---|---|
| `conftest.py` | — | Generadores de archivos sintéticos y `data\` temporal |
| `test_comun.py` | U01–U05 | Fechas, mezcla por mes, un archivo por año, `def` sobre `pre`, decimales exactos al reescribir, insumos y `procesados\` |
| `test_prepara.py` | U06–U17 | CMg (3 formatos y CMgR), potencia mensual/anual y prioridades, SSCC (criterio Power Query, estado por nombre, mes sin duplicar), nivel de contratación, |
| `test_psuf.py` | P01–P14 | Suficiencia: nombres y formatos del CEN, historial, acumulado, reliquidaciones, agrupación por central, migración y V16 |
| `test_scraper.py` | U18–U24 | Reglas de extracción, ZIP anidado, lectura por Range (baja menos de la mitad del ZIP), descarga completa sin Range, URLs, Definitivo antes que Preliminar, no usa otro mes |
| `test_validar_salidas.py` | U25–U39 | Cada control V01–V15 (V16 en `test_psuf.py`) y que la restauración deje `data\final` idéntico |
| `test_integracion.py` | I01–I09 | `main.py` completo: primera corrida, mes nuevo, idempotencia, restauración por validación / error / Ctrl+C, librería faltante, descarga simulada, argumentos inválidos |

---

## 9. Solución de problemas

| Síntoma | Causa | Solución |
|---|---|---|
| `Faltan librerías en este Python … selenium==…` | La librería no está en el Python de Windows (tenerla en WSL no sirve) | En cmd de Windows: el comando que muestra el mensaje |
| `[AVISO] … recurso(s) no encontrado(s)` | El CEN aún no publica ese mes (cada fuente tiene distinto desfase) | Ninguna; volver a correr el mes más adelante |
| `[ERROR] V09 Potencia … suma` / `V11 … Balance suma` | Archivo del CEN incompleto o corrupto | Revisar el Excel en `raw\<fuente>`; volver a descargarlo |
| `[ERROR] V14 … se perdieron los meses` | Se borró o reemplazó un CSV de `final`, o el insumo nuevo trae menos meses | Revisar qué fuente bajó. Si es legítimo (ej. el CEN corrigió), borrar `data\final\_resumen_validacion.json` y volver a correr |
| `[AVISO] V13 tecnologías sin homologar` | Tecnología nueva en el InformeSUF | Agregarla a `raw\diccionarios\Homologación potencia.xlsx` y correr `python main.py --solo-procesar` con el informe en `raw\psuf` |
| `El servidor no acepta descarga parcial` | Proxy o servidor sin HTTP Range | Ninguna; baja el ZIP completo (más lento) |
| `No se encontró Chrome ni Edge` | coordinador.cl respondió 403 y no hay navegador | Instalar Chrome, o descargar el Excel a mano a `raw\nivel_contratacion` y correr `--solo-procesar` |
| Power BI: `No se encuentra la carpeta 'C:\DashboardMercados\…'` | No se ha creado la ruta común en ese PC | Ejecutar `crear_ruta_dashboard.bat` (3.2) |
| Power BI refresca pero los números no cambian | El acceso apunta a otra carpeta, o se abrió el `.pbix` | En cmd: `dir C:\ /AL` para ver adónde apunta; usar el `.pbip` |

---

## 10. Limitaciones y problemas conocidos

**De las fuentes (no del procesamiento):**

- **CMg julio 2024** solo tiene datos del 1 al 14 (archivo `CMgBarras_15_min_Salida_2407_filtered`; aviso V07).
- **SSCC abril 2022:** el Excel del CEN trae PAGA con signo negativo y, en LUZ_DEL_NORTE/CO, RECIBE ≠ Balance (≈ 11,9 MM$). Se carga igual que antes.
- **Nivel de contratación dic-2019:** CERRO_DOMINADOR_CSP tiene Retiro Total ≠ Libre + Regulado (aviso V12).
- **Suficiencia, formato nuevo (desde 2510):** los nombres de empresa son la razón social (`ELEKTRAGEN` → `ELEKTRA GENERACIÓN S.A.`), lo que corta las series por empresa. Las tres centrales `Solar BESS` pasan a `Solares`, y unas pocas PMGD sin "PMGD" en el nombre quedan como no PMGD.
- **Suficiencia 2025–2026:** en algunas filas PMGD el CEN trae `CENTRAL` y `EMPRESA` intercambiadas.
- **Claves repetidas en el origen:** empresas con dos filas en el cuadro anual de potencia; varios ID por empresa y concepto en SSCC.

**Del modelo Power BI:**

- Los segmentadores de `Calendario[Año]` muestran todos los años del calendario (2019 en adelante), aunque la tabla de la página empiece después.

---

## 11. Historial de cambios

**Diciembre 2026: potencia de suficiencia desde el ZIP del balance**

- Desde 2510 el CEN reemplazó `InformeSUF…_PRO` por `PSuficiencia_PreAAMM`, dentro del ZIP `Balance_Psuf`. Se descarga y lee automáticamente; el formato antiguo sigue funcionando.
- Nuevo `psuf_historial` con todos los cálculos. `psuf_AAAA.csv` mantiene sus columnas y pasa a ser el valor vigente (5.3), con el estado nuevo `acumulado`.
- Una fila por central (antes algunas térmicas venían por unidad) en los años que se procesen desde ahora. La suma en MW no cambia.
- Un informe antiguo ya no reemplaza a uno más nuevo; un nombre no reconocido se avisa y no detiene el proceso; las filas sin central o con PSUF en texto se omiten con aviso.

**Noviembre 2026: revisión completa (formato del pipeline de generación)**

- **Pipeline:** `data\raw\<fuente>` → `scripts\prepara_*.py` → `data\final\<fuente>\<fuente>_AAAA.csv`, con mezcla por mes, `fecha_id` y lectura/escritura `round_trip`. Los insumos cargados pasan a `procesados\`.
- **Scraper:**
  - lee los ZIP de PLABACOM por rangos (solo el archivo necesario);
  - ahora descarga el cuadro de pago de potencia (`BPre Cuadro de Pago`), que antes no llegaba;
  - recupera CMg 2607, que venía comprimido dentro del ZIP y faltaba en el dashboard;
  - ya no usa un mes anterior sin avisar ni descarga los ZIP diarios de CMg.
- **Criterios:** la lógica de Power Query (SSCC, nivel de contratación, suficiencia) pasó a Python. Potencia separa el pago mensual (`pre`) del reliquidado (`def`), que antes se mezclaban bajo la misma columna.
- **Carga histórica:** `data\final` se construyó desde `data\processed` y coincide con lo que mostraba el dashboard: CMg idéntico mes a mes (2401–2608), potencia 2026 idéntica, SSCC con Balance ≈ 0.
- **Correcciones en SSCC** (cambian respecto del dashboard anterior):
  - junio 2022 estaba duplicado (`2206_def` y `2206_pre`); queda solo el definitivo;
  - dos pagos casi cero (2021-09 AASA, 2024-11 POZO_ALMONTE_SOLAR_2) que Power Query inflaba al quitar el "-" de un número en notación científica;
  - se agregan 2607 y 2608.
- **Validación:** 15 controles al final de cada corrida; respaldo en `%TEMP%` y restauración automática; verificación de librerías al inicio; código de salida 0/1 para el `.bat`.
- **Power BI:**
  - parámetro `RutaDatos` y `crear_ruta_dashboard.bat`;
  - calendario propio con relaciones por `fecha_id` (sin fecha/hora automática), meses en español;
  - eliminadas las 4 tablas de fechas automáticas, `Homologación meses`, las 21 consultas auxiliares (incluida `Homologación potencia`, ahora en Python) y la relación muchos-a-muchos SSCC ↔ Nivel de contratación;
  - respaldo previo en `data\_respaldo_2026-11-02\pbip_antes_fase5`.
- **Refresh de Power BI Service:** ya no lo dispara el pipeline; se hace a mano (no se usa `config.py`).
- **Pruebas:** 60 pruebas automáticas con datos sintéticos.

**Noviembre 2026: primera corrida completa**

- Reproceso de `data\raw` (mismos valores que la carga histórica) y descarga de 2026-07 a 2026-09: CMg 2607 recuperado.
- Suficiencia: los informes `PRO` del CEN traen `PSUF PRE` y `PSUF DEF`; se usa `PSUF DEF` (5.3).
- Descarga: un archivo aún no publicado se informa como `[AVISO]`, no como `[ERROR]`.
- Power BI: `CMg_solares`, `CMg_no_solares` y `Spread` pasan de columnas calculadas (con `EARLIER` sobre ≈ 33 millones de filas) a medidas; la hora 19 estaba en ambos grupos y la 20 solo en solares (ahora solar 9–19, no solar 1–8 y 20–24). Las tarjetas "Última Actualización" muestran el último mes con datos de la fuente de cada página (antes `TODAY()`).
- Power BI (Potencia): notas dinámicas de pagos preliminares y de suficiencia preliminar; Costos Marginales: los segmentadores de Año, Mes y Día filtran el gráfico de evolución.

---

## Autor

Pablo Inzunza Bustos
Unidad de Monitoreo y Regulación de Mercados Eléctricos
Ministerio de Energía – Gobierno de Chile
