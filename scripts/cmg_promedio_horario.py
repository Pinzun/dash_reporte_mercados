import pandas as pd
import glob
import os


# Procesar todos los archivos .xlsx en la carpeta
def calcula_cmg_promedio_horario(carpeta_entrada, carpeta_salida): 
    num=0
    for archivo in os.listdir(carpeta_entrada):
        if archivo.endswith('.csv'):
            ruta_archivo = os.path.join(carpeta_entrada, archivo)
            if num>=9:
                print(archivo)

                # Leer archivo
                df = pd.read_csv(ruta_archivo, sep= ';',encoding='latin-1')
                columnas_eliminar = ["nombre_barra", "tension", "INTERVALO", "Cuarto de hora"]
                columnas_presentes = [col for col in columnas_eliminar if col in df.columns]

                if columnas_presentes:
                    df = df.drop(columns=columnas_presentes)                
                df = df.rename(columns={"nombre_barra_cmg": "BARRA"}) 
                print(df.head())
                #filtro = (
                #        (df['FECHA'] == 20240801) &
                #        (df['HORA'] == 6) &
                #        (df['BARRA'] == 'A.CLARAS______066')
                #)
                #print(df[filtro])
                # Renombrar columna si es necesario
                columnas = df.columns.tolist()
                if 'CMgR[USD/MWh]' in columnas:
                    df.rename(columns={'CMgR[USD/MWh]': 'CMg[USD/MWh]'}, inplace=True)
                if 'CMg[mills/kWh]'in columnas:
                    df.rename(columns={'CMg[mills/kWh]': 'CMg[USD/MWh]'}, inplace=True)

                # Agrupar por fecha y hora, y calcular promedio de 'costos'
                promedio = df.groupby(["FECHA", "HORA","BARRA"], as_index=False)['CMg[USD/MWh]'].mean()



                #print(promedio.query("FECHA == 20240801 and HORA == 6 and BARRA == 'A.CLARAS______066'"))        # Guardar el nuevo archivo
                ruta_salida = os.path.join(carpeta_salida, archivo.split('.')[0]+'_promedio'+'.csv')
                promedio.to_csv(ruta_salida, index=False)
                num+=1
            else:
                num+=1


    
    return(print('Proceso terminado'))