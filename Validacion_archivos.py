import pandas as pd
import time
import os
import glob
import shutil
import sys
import warnings
import numpy as np
from Carga_AASS import subir_excel

def validar_archivos(ruta_aass, ruta_reporte):
    consolidado = subir_excel()