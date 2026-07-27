from jinja2 import Environment, FileSystemLoader
import os
import subprocess
from Carga_AASS import main_aass
from datetime import datetime
from Carga_CSTORES import main_cstores
from Validacion_1 import ejecutar_flujo_validacion
from HORA import fecha_hora

reporte_autoservicios = main_aass()
#reporte_cstores = main_cstores()

env = Environment(loader=FileSystemLoader("vistas"), autoescape=True)
os.makedirs("output", exist_ok=True)
edge_path = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
fecha_str, hora_str = fecha_hora()

#funcion generadora reportes
def generador_reportes(reporte_final, mundo):
    template = env.get_template(f"ReporteOT_{mundo}.html")
    html = template.render(rep1 = reporte_final)

    html_path = os.path.abspath(f"output/reporte_{mundo.lower()}_{fecha_str}-{hora_str}.html")
    pdf_path = os.path.abspath(f"output/reporte_{mundo.lower()}_{fecha_str}-{hora_str}.pdf")

    #Guardar html
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)

    #Generar pdf
    subprocess.run([
        edge_path,
        "--headless",
        "--disable-gpu",
        "--print-to-pdf-no-header",
        "--landscape",                 
        "--print-backgrounds",  
        "--virtual-time-budget=5000",           
        f"--print-to-pdf={pdf_path}",
        html_path
    ], check=True, capture_output=True)

    print(f"\nPDF de {mundo} generado correctamente")

#------------------------------------------------------------------------
#------------------------------------------------------------------------
reportes_generados = False

if reporte_autoservicios:
    generador_reportes(reporte_autoservicios, "AASS")
    reportes_generados = True

#if reporte_cstores:
#    generador_reportes(reporte_cstores, "CSTORES")
#    reportes_generados = True

#if reportes_generados:
#    ejecutar_flujo_validacion()