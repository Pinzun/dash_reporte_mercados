---
clase: aplicación
segmento: mercado
estado: activo
organismo: MEN
tecnologia: Python, Power BI
tags:
  - mercado_electrico
---

# Dashboard de Mercados Eléctricos

Herramienta de visualización en Power BI para el monitoreo de variables relevantes del mercado eléctrico. Contiene 4 pestañas: Energía, Potencia, SSCC y Costos Marginales.

---

## Estructura del proyecto

```
dash_reporte_mercados/
├── main.py                        ← Pipeline principal
├── config.py                      ← Credenciales (no subir a git)
├── .gitignore
├── data/
│   ├── descargados/               ← ZIPs y archivos descargados
│   │   ├── cp_potencia/
│   │   ├── sscc/
│   │   ├── cmg/
│   │   └── nivel_contratacion/
│   ├── raw/                       ← Archivos extraídos, listos para procesar
│   │   ├── cp_potencia/
│   │   └── cmg/
│   └── processed/                 ← Resultados finales que lee Power BI
│       ├── Cuadros de pago potencia/
│       └── Costos marginales/Post procesa/
└── scripts/
    ├── crea_cp_potencia.py
    ├── cmg_promedio_horario.py
    └── scraper/
        ├── descargador.py         ← Descarga desde PLABACOM y coordinador.cl
        ├── extractor.py           ← Extrae archivos relevantes de los ZIPs
        ├── utils.py
        └── browser_session.py
```

---

## Configuración inicial

### 1 — Dependencias

```bash
pip install pandas requests msal geopandas shapely openpyxl
```

### 2 — Credenciales (`config.py`)

Crea el archivo `config.py` en la raíz del proyecto:

```python
# config.py — NO subir a git
TENANT_ID     = "id-de-directorio-azure"
CLIENT_ID     = "id-de-cliente-azure"
CLIENT_SECRET = "valor-del-secreto"
WORKSPACE_ID  = "851364e3-0208-461a-a944-913e059ecaaf"
DATASET_ID    = "e46b81a9-403b-4914-bc0f-41392312e730"
```

Estas credenciales corresponden a la app `dashboard-mercados-refresh` registrada en Microsoft Entra ID con acceso de Miembro al workspace **D. MERCADOS ELÉCTRICOS** en Power BI Service.

Agrega `config.py` al `.gitignore`:

```bash
echo "config.py" >> .gitignore
```

---

## Uso del pipeline

### Actualización mensual completa

```bash
python main.py --anio 2026 --mes 7
```

Ejecuta las 4 etapas en orden:

1. **Descarga** → `data/descargados/`
2. **Extracción** → `data/raw/`
3. **Proceso** → `data/processed/`
4. **Refresh** → Power BI Service

### Opciones

```bash
# Solo descargar y extraer (sin procesar ni refrescar)
python main.py --anio 2026 --mes 7 --solo-descargar

# Solo procesar y refrescar (si los archivos ya están en raw/)
python main.py --anio 2026 --mes 7 --solo-procesar
```

### Descarga manual por fuente

```bash
python scripts/scraper/descargador.py te    --anio 2026 --mes 7   # Transferencias económicas
python scripts/scraper/descargador.py psuf  --anio 2026 --mes 7   # Suficiencia de potencia
python scripts/scraper/descargador.py sscc  --anio 2026 --mes 7   # Balance SSCC
python scripts/scraper/descargador.py nc    --anio 2026 --mes 7   # Nivel de contratación
python scripts/scraper/descargador.py cmg   --inicio 2026-07-01 --fin 2026-07-31
```

---

## Fuentes de datos por pestaña

### Energía

| Archivo                                                      | Fuente         | Descargador |
| ------------------------------------------------------------ | -------------- | ----------- |
| Nivel de contratación (`Nivel-de-Contratacion-YYMM-vN.xlsx`) | coordinador.cl | `nc`        |

El archivo se publica el mes siguiente al de los datos (junio → carpeta julio).
Busca automáticamente la versión más alta disponible (`v1` → `v5`).

### Potencia

| Archivo                                             | Fuente      | Descargador |
| --------------------------------------------------- | ----------- | ----------- |
| Suficiencia (`Balance_Psuf_YYMM_def.zip`)           | PLABACOM S3 | `psuf`      |
| Cuadros de pago (`03 Bases de Datos_YYMM_BD01.zip`) | PLABACOM S3 | `te`        |

**Importante (README original):** mantener solo un informe de suficiencia por año — el más reciente. Revisar [coordinador.cl](https://www.coordinador.cl/mercados/documentos/potencia-de-suficiencia/) antes de usar la versión de plabacom.

### SSCC

| Archivo                                        | Fuente      | Descargador |
| ---------------------------------------------- | ----------- | ----------- |
| Balance SSCC (`Balance_SSCC_YYYY_mmm_def.zip`) | PLABACOM S3 | `sscc`      |

Extrae `1_CUADROS_PAGO_SSCC_YYMM_def.xlsm` hacia `data/raw/sscc/`.

### Costos Marginales

| Archivo                                      | Fuente                              | Descargador      |
| -------------------------------------------- | ----------------------------------- | ---------------- |
| CMg mensual (`cmgYYMM_15min_formateado.csv`) | PLABACOM S3 vía `03 Bases de Datos` | `te` → extractor |

El CSV se extrae del ZIP `03 Bases de Datos` hacia `data/raw/cmg/` y luego lo procesa `cmg_promedio_horario.py`.

---

## Notas de operación

- Los archivos ya descargados se omiten automáticamente — el pipeline es idempotente.
- El refresh de Power BI Service se dispara al final del pipeline. El modelo semántico puede tardar unos minutos en actualizarse en el servicio.
- Si el secreto de `config.py` expira (caduca a los 24 meses), generar uno nuevo en Microsoft Entra ID → app `dashboard-mercados-refresh` → Certificados y secretos.
- Los archivos `CmgBarrasComparativo*.csv` (de los ZIPs diarios de CMG) **no** se extraen — tienen estructura distinta y no son procesados por `cmg_promedio_horario.py`.
