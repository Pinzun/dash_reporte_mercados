---
clase: aplicación
segmento: mercado
estado: wip
organismo: MEN
tecnologia: Python
tags:
  - mercado_electrico
---

El Dashboard es una herramienta gráfica que permite visualizar de manera integrada una serie de variables relevantes para el monitoreo de [[Mercados mayoristas]]. En términos de estructura es un visualizador desarrollado en PowerBI que tiene 4 pestañas:

- Energía
- Potencia
- SSCC
- Costos marginales
  A continuación se describe en detalle cada una de las pestañas

## [[Energía]]

La pestaña de energía tiene 2 gráficas principales, una que muestra las valorizaciones de inyecciones y retiros y otra gráfica que indica la inyección física/valorizada total en el [[Sistema Eléctrico Nacional|SEN]] de manera mensual para un año en particular, el que puede ser seleccionado mediante un filtro. Además es posible filtrar por mes dentro de un año (a mi parecer este filtro no es necesario). Estos filtros se encuentran en el área izquierda de la pestaña, en donde también se pueden encontrar filtros por empresa y físico/valorizado.

Ambas gráficas se nutren de la tabla nivel de contratación la que a su vez se completa a partir del archivo del mismo nombre que se descarga a partir de [Información de contratación- coordinador.cl](https://www.coordinador.cl/reportes/documentos/informacion-de-contratacion-art-183-ds-125/) . Para actualizar estas gráficas solo basta descargar el archivo y guardarlo en la carpeta correspondiente.

## [[Potencia]]

La visualización contiene 3 gráficos, en la parte superior se encuentran datos de potencia de suficiencia en MW por tecnología y por empresa. Por ese parte en el sector inferior se encuentra una gráfica en la que se muestra la potencia valorizada pata todos los años desde el 2021 al presente. En esta pestaña el filtro principal es por año y afecta solo a los gráficos superiores.

A diferencia de la pestaña energía los gráficos de potencia se nutren de dos tablas:

- Potencia de suficiencia: gráficos superiores
- cuadros de pago potencia: gráfico inferior

Para actualizar la tabla potencia de suficiencia basta con extraer los informes de suficiencia de potencia desde el balance de potencia descargado de [plabacom.com](https://plabacom.coordinador.cl/pages), se debe prestar atención a que cada año solo exista en informe por año, manteniendo solo el más actual del año.

Por su parte para completar la tabla cuadros de pago potencia basta con descargar todos los archivos de cuadro de pago desde los balances de potencia desde [plabacom](https://plabacom.coordinador.cl/pages) al hacer esta descarga se debe procurar descargar la información definitiva en su versión más alta, sino hay disponible una versión definitiva se puede usar la preliminar manteniendo la misma consideración respecto a las versiones. El script `crea_cp_potencia.py` trabaja con estos archivos y crea un documento procesable por el Dashboard, antes de ejecutar este procedimiento es importante revisar que en [coordinador.cl](https://www.coordinador.cl/mercados/documentos/potencia-de-suficiencia/) no se encuentren balances definitivos para el año que se pretende consultar en plabacom.

## [[SSCC]]

La pestaña de SSCC tiene dos gráficos, uno que muestra la evolución mensual de pagos y otro que muestra el balance mensual de pagos por empresa. Ambos dependen de la tabla cuadros de pago SSCC la que se extrae del balance de SSCC descargado desde plabacom.

## [[Costos marginales]]

Esta pestaña muestra 3 gráficas con títulos auto explicativos:

- Evolución de promedio diarios de costos marginales
- Promedio de costos marginales
- Spread de costos marginales

Todos los gráficos de esta visualización dependen de la tabla Costos marginales. Para construir esta tabla se debe extraer el archivo cuyo nombre esta en el formato `cmg_AAMM_15min_formateado` el que debe ser procesado por el código `cmg_promedio_horario.py` para obtener una aproximación del valor horario de los costos marginales.
