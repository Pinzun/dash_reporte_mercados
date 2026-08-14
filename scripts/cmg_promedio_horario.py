import pandas as pd
import glob
import os


# Procesar todos los archivos .xlsx en la carpeta
def calcula_cmg_promedio_horario(carpeta_entrada, carpeta_salida):
    for archivo in os.listdir(carpeta_entrada):
        # Solo procesar archivos formateados mensuales
        if not archivo.endswith('.csv'):
            continue
        if 'formateado' not in archivo.lower():
            continue

        ruta_archivo = os.path.join(carpeta_entrada, archivo)
        print(archivo)

        df = pd.read_csv(ruta_archivo, sep=';', encoding='latin-1')

        columnas_eliminar = ["nombre_barra", "tension", "INTERVALO", "Cuarto de hora"]
        columnas_presentes = [col for col in columnas_eliminar if col in df.columns]
        if columnas_presentes:
            df = df.drop(columns=columnas_presentes)

        df = df.rename(columns={"nombre_barra_cmg": "BARRA"})

        # Normalizar nombre de columna CMg
        columnas = df.columns.tolist()
        if 'CMgR[USD/MWh]' in columnas:
            df.rename(columns={'CMgR[USD/MWh]': 'CMg[USD/MWh]'}, inplace=True)
        if 'CMg[mills/kWh]' in columnas:
            df.rename(columns={'CMg[mills/kWh]': 'CMg[USD/MWh]'}, inplace=True)

        if 'CMg[USD/MWh]' not in df.columns:
            print(f"  [WARN] Sin columna CMg[USD/MWh] en {archivo}, se omite.")
            continue

        promedio = df.groupby(
            ["FECHA", "HORA", "BARRA"], as_index=False
        )['CMg[USD/MWh]'].mean()

        ruta_salida = os.path.join(
            carpeta_salida,
            archivo.split('.')[0] + '_promedio.csv'
        )
        promedio.to_csv(ruta_salida, index=False)

    return print('Proceso terminado')