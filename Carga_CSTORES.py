import pandas as pd
import time
import os
import glob
import shutil
import sys
import warnings
import numpy as np

def barra_de_carga(actual, total, largo_barra=40, mensaje="Procesando..."):
    porcentaje_completo = (actual / total)
    num_caracteres_llenos = int(porcentaje_completo * largo_barra)
    caracter_lleno = '█'
    caracter_vacio = '-'

    barra = (caracter_lleno * num_caracteres_llenos) + (caracter_vacio * (largo_barra - num_caracteres_llenos))

    texto_salida = f"{mensaje} |{barra}| {int(porcentaje_completo * 100)}% ({actual}/{total})"
    
    print(texto_salida, end='\r', file=sys.stdout)



def subir_excel(hoja):
    carpeta = r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\ESCRITORIO\CODBARRA\CARPETA1'
    archivos = glob.glob(os.path.join(carpeta, '*.xlsx'))
    #archivos = glob.glob(os.path.join(carpeta, '*.parquet'))
    dataframes = []
    total_archivos = len(archivos)
    
    if total_archivos > 0:

        print(f"\n--- Iniciando consolidación para la hoja: **{hoja}** ---")

    for i, archivo in enumerate(archivos):
        df = pd.read_excel(archivo, sheet_name=hoja)
        #df = pd.read_parquet(archivo, sheet_name=hoja)
        #if not df.empty:
        dataframes.append(df)
        barra_de_carga(actual=i + 1, total=total_archivos, mensaje=f"Leyendo archivos de '{hoja}'")

    with warnings.catch_warnings():
        warnings.simplefilter("ignore", FutureWarning)
        
        if dataframes:
            df_completo = pd.concat(dataframes, ignore_index=True)

        else:
            df_completo = pd.DataFrame(dataframes)
    
    return df_completo


def generar_reporte_faltantes(df_faltantes, df_base_tiendas):

    reportes = []

    todas_tiendas = df_base_tiendas["tienda"].unique()

    for tienda in todas_tiendas:

        df_tienda = df_faltantes[df_faltantes["tienda"] == tienda]

        faltantes_detalle = []

        if not df_tienda.empty:

            for _, r in df_tienda.iterrows():
                faltantes_detalle.append({
                    "grupo": r["grupo"]
                })

        reportes.append({
            "tienda": tienda,
            "faltantes_detalle": faltantes_detalle
        })

    return reportes


def generar_reporte_presencia(df_metrics_tt_session):

    reportes = []

    for outlet, df_grp_pop in df_metrics_tt_session.groupby("OutletName"):

        presencia_detalle = []

        df_grp_pop = df_grp_pop.sort_values("Orden")

        for _, r in df_grp_pop.iterrows():

            presencia_detalle.append({
                "orden": int(r["Orden"]),
                "desc": r["Description"],
                "enc": r["Value"],          
                "obj": r["MaxTarget"] 
            })

        reportes.append({
            "tienda": outlet,
            "presencia_detalle": presencia_detalle
        })

    return reportes

#PRUEBA REPORTE OT

def generar_reporte_POP(df_POPs):

    reportes = []

    for outlet, df_grp in df_POPs.groupby("OutletName"):

        pop = []

        for _, r in df_grp.iterrows():

            pop.append({
                "material": r["QuestionText"],
                "nombre_pop": r["LocalQuestionText"],          
                "valor": r["AnswerValue"] 
            })

        reportes.append({
            "tienda": outlet,
            "pops": pop
        })

    return reportes

#PRUEBA REPORTE OT

#------------------------------------------------------------------------------
def dividir_en_columnas(lista, n=2): #cambiamos 3 a 2
    k, m = divmod(len(lista), n)
    return [lista[i*k + min(i, m):(i+1)*k + min(i+1, m)] for i in range(n)]
#------------------------------------------------------------------------------

def generar_reportes_KPI(df_metrics_session):

    diccionario_tiendas = {}

    for (outlet, programa, subprog), df_grp in df_metrics_session.groupby(['OutletName','Programa','SubPrograma'], sort=False):

        filas = df_grp.to_dict('records')
        diccionario_tiendas\
            .setdefault(outlet, {})\
            .setdefault(programa, {})[subprog] = filas

    reportes = []

    for outlet, data_tienda in diccionario_tiendas.items():
        df_tienda = df_metrics_session[df_metrics_session["OutletName"] == outlet]

        fila_info = df_tienda.iloc[0]

        codigo = int(fila_info["OutletCode"])

        fecha = fila_info["SessionStartDateTime"].strftime("%d/%m/%Y")

        hora = (fila_info["SessionStartDateTime"]-pd.Timedelta(hours=5)).strftime("%H:%M:%S")
        col1 = []
        for programa, subprogramas in data_tienda.items():
            for subprog, filas in subprogramas.items():
                rows = []
                for r in filas:
                    rows.append({
                        "programa": r["Nombre"],
                        "encontrado": r["Value"],
                        "objetivo": r["MaxTarget"],
                        "max": r["MaxPoints"],
                        "puntaje": r["Score"],
                        "avance": r["Avance"]
                    })

                col1.append({
                    "titulo": f"{programa} - {subprog}",
                    "rows": rows
                })
        col1, col2 = dividir_en_columnas(col1, 2) # eliminamos col 3 y cambiamos 3 por 2
        
        reportes.append({
            "tienda": outlet,
            "codigo": codigo,
            "fecha": fecha,
            "hora": hora,
            "score": round(sum(r["Score"]
                        for p in data_tienda.values()
                        for s in p.values()
                        for r in s), 2),
            "col1": col1,
            "col2": col2
            #"col3": col3
        })

    return reportes


def unir_reportes(reporte_kpi, reporte_imperdonable, reporte_complementario, reporte_presencia, reporte_POP):

    imperdonable_por_tienda = {
        r["tienda"]: r for r in reporte_imperdonable
    }

    complementario_por_tienda = {
        r["tienda"]: r for r in reporte_complementario
    }

    presencia_por_tienda = {
        r["tienda"]: r for r in reporte_presencia
    }

    POP_por_tienda = {
        r["tienda"]: r for r in reporte_POP
    }

    rep_final = []

    for r_kpi in reporte_kpi:

        tienda = r_kpi["tienda"]

        r_pres = presencia_por_tienda.get(tienda, {})
        r_imp = imperdonable_por_tienda.get(tienda, {})
        r_comp = complementario_por_tienda.get(tienda, {})
        r_pop = POP_por_tienda.get(tienda, {})

        rep_final.append({
            "tienda": tienda,
            "codigo": r_kpi.get("codigo", ""),
            "fecha": r_kpi.get("fecha", ""),
            "hora": r_kpi.get("hora", ""),
            "score": r_kpi.get("score", 0),
            "col1": r_kpi.get("col1", []),
            "col2": r_kpi.get("col2", []),
            "col3": r_kpi.get("col3", []),

            "presencia_detalle": r_pres.get("presencia_detalle", []),

            "pops": r_pop.get("pops", []),

            "faltantes_imperdonables": r_imp.get("faltantes_detalle", []),

            "faltantes_complementarios": r_comp.get("faltantes_detalle", [])
        })

    return rep_final


def main_cstores():

    hojas = ['IR_Actual', 'IR_InventoryPricing', 'IR_Metrics', 'IR_MQ', 'IR_Scenes', 'IR_Sessions']
    lista_df = []

    for hoja in hojas:
        lista_df.append(subir_excel(hoja))

    time.sleep(5)

    reporte_final_cstores = []

    if len(lista_df[0]) > 0:

        df_metrics_pl = lista_df[2][lista_df[2]['ConsideredForScoring'] == True].copy()
        #df_metrics_pl['Avance'] = round((df_metrics_pl['Value'] / df_metrics_pl['MaxTarget'].replace(0,np.nan) * 100).fillna(0),2)
        df_metrics_pl['Value_num'] = pd.to_numeric(df_metrics_pl['Value'], errors='coerce')
        df_metrics_pl['MaxTarget_num'] = pd.to_numeric(df_metrics_pl['MaxTarget'], errors='coerce')
        df_metrics_pl['Avance'] = ((df_metrics_pl['Value_num'] / df_metrics_pl['MaxTarget_num'] * 100))
        df_metrics_pl['Avance'] = df_metrics_pl['Avance'].replace([np.inf, -np.inf], np.nan).fillna(0).round(2)
        df_metricas_tt = lista_df[2].copy()
        df_metrics_pl[['Programa', 'SubPrograma', 'Nombre']] = df_metrics_pl['ProgramArea'].str.split('-', expand=True)
        df_metrics_pl.sort_values(by = ['Programa', 'SubPrograma', 'Nombre'], inplace=True)
        df_metrics = df_metrics_pl[['ID', 'SessionUID', 'ProgramArea', 'ConsideredForScoring', 'Value', 'MaxPoints', 'MaxTarget', 'Score', 'Avance', 'Programa', 'SubPrograma', 'Nombre']]
        df_sessions = lista_df[5].copy()

        #-------------------------------------
        #Lista POP's
        df_MQ_previo = lista_df[3].copy()
        df_MQ = df_MQ_previo[df_MQ_previo["QuestionText"].str.contains("POP", case=False, na=False)][['SessionUID', 'QuestionText', 'LocalQuestionText', 'AnswerValue']].copy()
        df_POPs = df_sessions[['SessionUId','OutletName']].merge(df_MQ[['SessionUID', 'QuestionText', 'LocalQuestionText', 'AnswerValue']], left_on='SessionUId', right_on='SessionUID', how='left').copy()

        #------------------------------------

        df_frentes = lista_df[0].copy()
        df_frentes_tiendas = df_frentes.merge(df_sessions[['SessionUId', 'OutletName']], left_on='SessionUID', right_on='SessionUId', how='left')
        df_nduplicados = df_frentes_tiendas.drop_duplicates(subset=["OutletName", "ProductName"])
        df_nduplicados = df_nduplicados[['SessionUId', 'ProductName', 'SKU', 'BrandName', 'ProductCategory', 'SingleFacings', 'IsForeign', 'OutletName']]
        df_imperdonables = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\GRUPOS_CS_1125.xlsx')
        df_complementario = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\GRUPOS_CS_1125.xlsx', sheet_name = 'EST')
        df_detalle_group = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\BD_SKU_RED_DETALLE.xlsx')
        df_detalle_group = df_detalle_group[['Product', 'SKU', 'Product Group Definition Name']]
        df_frentes_grupo = df_nduplicados.merge(df_detalle_group[['Product', 'Product Group Definition Name']], left_on='ProductName', right_on='Product', how='left')
        df_imperdonables_tienda = df_imperdonables.merge(df_frentes_grupo[['Product Group Definition Name', 'OutletName']], left_on=['IMPERDONABLES_1125'], right_on=['Product Group Definition Name'], how='left')
        df_complementarios_tienda = df_complementario.merge(df_frentes_grupo[['Product Group Definition Name', 'OutletName']], left_on=['COMPLEMENTARIOS_1125'], right_on=['Product Group Definition Name'], how='left')
        df_imperdonables_tienda.drop_duplicates(subset=["OutletName", "IMPERDONABLES_1125"], inplace=True)
        df_complementarios_tienda.drop_duplicates(subset=["OutletName", "COMPLEMENTARIOS_1125"], inplace=True)

        df_tiendas_imperdonable = df_imperdonables_tienda['OutletName'].unique()
        df_tiendas_complementario = df_complementarios_tienda['OutletName'].unique()

        df_total_imperdonables = pd.MultiIndex.from_product(
            [df_tiendas_imperdonable, df_imperdonables["IMPERDONABLES_1125"]],
            names=["tienda", "grupo"]
        ).to_frame(index=False)

        df_total_complementario = pd.MultiIndex.from_product(
            [df_tiendas_complementario, df_complementario["COMPLEMENTARIOS_1125"]],
            names=["tienda", "grupo"]
        ).to_frame(index=False)

        df_faltantes = df_total_imperdonables.merge(df_imperdonables_tienda,left_on=["tienda", "grupo"], right_on=['OutletName', 'Product Group Definition Name'],how="left",indicator=True)
        df_faltantes = df_faltantes[df_faltantes["_merge"] == "left_only"]
        df_faltantes = df_faltantes[["tienda", "grupo"]]

        validacion_energy = df_faltantes['grupo'].str.startswith('SKU C-Energy', na=False)
        conteo_Energy = (df_faltantes[validacion_energy].groupby('tienda').size())
        eliminar_Energy = conteo_Energy[conteo_Energy <= 4].index


        validacion_flashlyte = df_faltantes['grupo'].str.startswith('SKU C-Sueros', na=False)
        conteo_Flashlyte = (df_faltantes[validacion_flashlyte].groupby('tienda').size())
        eliminar_Flashlyte = conteo_Flashlyte[conteo_Flashlyte <= 1].index

        df_faltantes = df_faltantes[~((df_faltantes['tienda'].isin(eliminar_Energy)) & (validacion_energy)) &
                                ~((df_faltantes['tienda'].isin(eliminar_Flashlyte)) & (validacion_flashlyte))]

        df_faltantes_complementario = df_total_complementario.merge(df_complementarios_tienda,left_on=["tienda", "grupo"], right_on=['OutletName', 'Product Group Definition Name'],how="left",indicator=True)
        df_faltantes_complementario = df_faltantes_complementario[df_faltantes_complementario["_merge"] == "left_only"]
        df_faltantes_complementario = df_faltantes_complementario[["tienda", "grupo"]]


        df_metrics_session_preliminar = df_metrics.merge(df_sessions[['SessionUId', 'OutletName', 'OutletCode', 'SessionStartDateTime']], left_on='SessionUID', right_on='SessionUId', how='left')
        df_metrics_tt_session_preliminar_prev = df_metricas_tt.merge(df_sessions[['SessionUId', 'OutletName', 'OutletCode']], left_on='SessionUID', right_on='SessionUId', how='left')
        df_tiendas_grupos = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\RELACIONES_CS_1125.xlsx')
        df_metrics_tt_session_preliminar = df_metrics_tt_session_preliminar_prev.merge(df_tiendas_grupos[['CustomerName', 'CustomerCode', 'SalesGroupName']], left_on='OutletCode', right_on='CustomerCode', how='left')

        orden_por_tienda = {
            "PRIMAX": {
                "OBJ CABECERA + CABECERA FRIA": 1,
                "OBJ ISLA/RUMA": 2,
                "OBJ OBM 7 LT ACL": 3,
                "OBJ OBM ALTA CARGA ACL": 4,
                "OBJ EDF NO CABECERA": 5,
                "OBJ PUERTAS DE FRIO": 6
            },
            "REPSOL": {
                "OBJ CABECERA + CABECERA FRIA": 1,
                "OBJ ISLA/RUMA": 2,
                "OBJ OBM 7 LT ACL": 3,
                "OBJ OBM ALTA CARGA ACL": 4,
                "OBJ EDF NO CABECERA": 5,
                "OBJ PUERTAS DE FRIO": 6
            },
            "TAMBO": {
                "OBJ CABECERA + CABECERA FRIA": 1,
                "OBJ ISLA/RUMA": 2,
                "OBJ OBM 7 LT ACL": 3,
                "OBJ OBM ALTA CARGA ACL": 4,
                "OBJ EDF NO CABECERA": 5,
                "OBJ PUERTAS DE FRIO": 6
            },
            "OXXO": {
                "OBJ CABECERA + CABECERA FRIA": 1,
                "OBJ ISLA/RUMA": 2,
                "OBJ OBM 7 LT ACL": 3,
                "OBJ OBM ALTA CARGA ACL": 4,
                "OBJ EDF NO CABECERA": 5,
                "OBJ PUERTAS DE FRIO": 6,
                "OBJ KOXKA": 7
            }
        }

        def obtener_orden(row):
            tienda = row["SalesGroupName"]
            descripcion = row["Description"]
            
            if tienda in orden_por_tienda:
                return orden_por_tienda[tienda].get(descripcion, 9999)
            
            return 9999

        df_metrics_tt_session_preliminar["Orden"] = df_metrics_tt_session_preliminar.apply(obtener_orden, axis=1)
        df_metrics_tt_session_preliminar = df_metrics_tt_session_preliminar[df_metrics_tt_session_preliminar["Orden"] != 9999].copy().reset_index(drop=True)

        df_metrics_session = df_metrics_session_preliminar[['ProgramArea', 'Value', 'MaxTarget', 'MaxPoints', 'Score', 'Avance', 'OutletCode', 'SessionStartDateTime', 'OutletName', 'Programa', 'SubPrograma', 'Nombre']].copy()
        df_metrics_session['Nombre Programa'] = df_metrics_session['Programa'] + ' - ' + df_metrics_session['SubPrograma']

        orden_nombre_programa = {
            'Cross - Cross': 1,
            'Disponibilidad - Disponibilidad': 2,
            'SOCI - Lineal Frio' : 3,
            'SOCI - Total Tienda': 4,
            'Precio - Precio' : 5,
            'POP y Precio - POP y Precio' : 6,
            'POC - Presencia' : 7,
            'SOVI - Total Tienda' : 8
        }

        df_metrics_session['Orden'] = df_metrics_session['Nombre Programa'].map(orden_nombre_programa)
        df_metrics_session.sort_values(by=['OutletName', 'Orden'], inplace=True)

        df_metrics_tt_session = df_metrics_tt_session_preliminar[df_metrics_tt_session_preliminar['ProgramArea'] == "POC-Presencia-Presencia POC"].copy()[['Orden', 'ProgramArea', 'OutletName', 'Description', 'Value', 'MaxTarget']]
        df_metrics_tt_session.sort_values(by=['OutletName', 'Orden'], inplace=True)

        reporte_kpi = generar_reportes_KPI(df_metrics_session)
        reporte_presencia = generar_reporte_presencia(df_metrics_tt_session)
        reporte_imperdonables = generar_reporte_faltantes(df_faltantes, df_total_imperdonables)
        reporte_complementario = generar_reporte_faltantes(df_faltantes_complementario, df_total_complementario)
        reporte_POP = generar_reporte_POP(df_POPs)

        reporte_final_cstores = unir_reportes(reporte_kpi, reporte_imperdonables, reporte_complementario, reporte_presencia, reporte_POP)

    else: 
        print("No hay archivos en la ruta CSTORES...")
        
    return reporte_final_cstores

if __name__ == '__main__':
    main_cstores()