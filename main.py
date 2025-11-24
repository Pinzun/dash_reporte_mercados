# main.py
from pathlib import Path
from scripts.crea_cp_potencia import crea_cp_potencia
from scripts.cmg_promedio_horario import calcula_cmg_promedio_horario
from scripts.scraper_main import descargar_plabacom

main_folder = Path(__file__).parent
data_folder_cp_potencia = main_folder / "raw" /"cp_potencia"
data_folder_cmg = main_folder / "raw" / "cmg"
resultados_folder = main_folder / "Datos" 
url=



def main():
    dict_df, full_df = crea_cp_potencia(data_folder_cp_potencia, resultados_folder / "Potencia de suficiencia" / "CP_Potencia_25_pre.xlsx")
    print("DataFrames creados desde los archivos de CP Potencia.")
    calcula_cmg_promedio_horario(data_folder_cmg, resultados_folder / "Costos marginales" / "Post procesa")
    print("Cálculo de CMg promedio horario completado.")
    descargar_plabacom(url: str, carpeta: Path = Path("Datos"))


if __name__ == "__main__":
    main()