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
    carpeta = r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\ESCRITORIO\CODBARRA\CARPETA2'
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
        nombre_archivo = os.path.basename(archivo)
        df["NOMBRE ARCHIVO"] = nombre_archivo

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

    for llave, df_grp in df_metrics_tt_session.groupby("LLAVE"):

        presencia_detalle = []

        df_grp = df_grp.sort_values("Orden")

        for _, r in df_grp.iterrows():

            presencia_detalle.append({
                "orden": int(r["Orden"]),
                "desc": r["Description"],
                "enc": r["Value"],          
                "obj": r["MaxTarget"] 
            })

        reportes.append({
            "tienda": llave,
            "presencia_detalle": presencia_detalle
        })

    return reportes


#---------------------------------------------------------------------------------
# NUEVO CHECKOUT
#---------------------------------------------------------------------------------

def generar_reporte_checkout(df_checkout_valores_finales):

    reportes = []

    for llave, df_tienda in df_checkout_valores_finales.groupby("LLAVE"):

        grupos = []

        for _, r in df_tienda.iterrows():

            grupos.append({
                "Grupo": r["Grupo"],
                "Cantidad": int(r["CANTIDAD"])
            })

        reportes.append({
            "tienda": llave,
            "grupos": grupos
        })

    return reportes

#------------------------------------------------------------------------------
def dividir_en_columnas(lista, n=2): #cambiamos 3 a 2
    k, m = divmod(len(lista), n)
    return [lista[i*k + min(i, m):(i+1)*k + min(i+1, m)] for i in range(n)]
#------------------------------------------------------------------------------

def generar_reportes_KPI(df_metrics_session):

    diccionario_tiendas = {}

    for (llave, programa, subprog), df_grp in df_metrics_session.groupby(['LLAVE','Programa','SubPrograma']):

        filas = df_grp.to_dict('records')
        diccionario_tiendas\
            .setdefault(llave, {})\
            .setdefault(programa, {})[subprog] = filas

    reportes = []

    for llave, data_tienda in diccionario_tiendas.items():
        df_tienda = df_metrics_session[df_metrics_session["LLAVE"] == llave]

        fila_info = df_tienda.iloc[0]

        codigo = int(fila_info["OutletCode"])

        fecha = fila_info["SessionStartDateTime"].strftime("%d/%m/%Y")

        hora = (fila_info["SessionStartDateTime"]-pd.Timedelta(hours=5)).strftime("%H:%M:%S")

        question = fila_info["QuestionText"]

        answer_value = fila_info["AnswerValue"] 

        observacion = fila_info['Observacion']

        encontrados = int(fila_info['Encontrado'])

        #---------------------------------------------
    

        #------------------------------------------

        col1 = []
        col0 = []
        col3 = []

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

        
        col0.append({"question": question, "answer_value": answer_value})

        col3.append({"observacion": observacion, "encontrado": encontrados})


        reportes.append({
            "tienda": llave,
            "codigo": codigo,
            "fecha": fecha,
            "hora": hora,
            "score": round(sum(r["Score"]
                        for p in data_tienda.values()
                        for s in p.values()
                        for r in s), 2),
            "pregunta_cajas": col0,
            "equipo_lineal_frio": col3,
            "col1": col1,
            "col2": col2
            #"col3": col3

        })

    return reportes


def unir_reportes(reporte_kpi, reporte_presencia, reporte_imperdonable_n, reporte_checkout, reporte_complementario_n = {}, reporte_imperdonable_e = {}, reporte_complementario_e = {}):

    presencia_por_tienda = {
        r["tienda"]: r for r in reporte_presencia
    }

    imperdonable_por_tienda_n = {
        r["tienda"]: r for r in reporte_imperdonable_n
    }

    complementario_por_tienda_n = {
        r["tienda"]: r for r in reporte_complementario_n
    }

    imperdonable_por_tienda_e = {
        r["tienda"]: r for r in reporte_imperdonable_e
    }

    complementario_por_tienda_e = {
        r["tienda"]: r for r in reporte_complementario_e
    }

    checkout_por_tienda = {
        r["tienda"]: r for r in reporte_checkout
    }

    rep_final = []

    for r_kpi in reporte_kpi:

        tienda = r_kpi["tienda"]

        r_pres = presencia_por_tienda.get(tienda, {})
        r_imp_n = imperdonable_por_tienda_n.get(tienda, {})
        r_comp_n = complementario_por_tienda_n.get(tienda, {})
        r_imp_e = imperdonable_por_tienda_e.get(tienda, {})
        r_comp_e = complementario_por_tienda_e.get(tienda, {})
        r_check = checkout_por_tienda.get(tienda, {})

        rep_final.append({
            "tienda": tienda.split("+",1)[0],
            "codigo": r_kpi.get("codigo", ""),
            "fecha": r_kpi.get("fecha", ""),
            "hora": r_kpi.get("hora", ""),
            "score": r_kpi.get("score", 0),
            "col1": r_kpi.get("col1", []),
            "col2": r_kpi.get("col2", []),
            "pregunta_cajas": r_kpi.get("pregunta_cajas", []),

            "equipo_lineal_frio": r_kpi.get("equipo_lineal_frio", []),

            "presencia_detalle": r_pres.get("presencia_detalle", []),

            "faltantes_imperdonables": r_imp_n.get("faltantes_detalle", []) + r_imp_e.get("faltantes_detalle", []),

            "faltantes_complementarios": r_comp_n.get("faltantes_detalle", []) + r_comp_e.get("faltantes_detalle", []),

            "reporte_checkout": r_check.get("grupos", [])
        })

    return rep_final

def main_aass():

    hojas = ['IR_Actual', 'IR_InventoryPricing', 'IR_Metrics', 'IR_MQ', 'IR_Scenes', 'IR_Sessions']


    lista_df = []

    for hoja in hojas:
        lista_df.append(subir_excel(hoja))

    time.sleep(5)

    reporte_final_aass = []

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

        #--------------------------------
        #Conteo de cajas
        df_MQ_previo = lista_df[3].copy()
        preguntas = ['Cuantas cajas hay sin contar la zona de autocobro?']#,'Cuantas cajas en la zona de cajas rápidas hay?']
        df_MQ = df_MQ_previo[df_MQ_previo['QuestionText'].str.lower().isin([p.lower() for p in preguntas])][['SessionUID','QuestionText', 'AnswerValue']].copy()
        df_sessions = df_sessions.merge(df_MQ[['SessionUID', 'QuestionText', 'AnswerValue']], left_on = 'SessionUId', right_on = 'SessionUID', how='left').copy()
        #--------------------------------

        df_frentes = lista_df[0].copy()
        df_frentes_tiendas = df_frentes.merge(df_sessions[['SessionUId', 'OutletName']], left_on='SessionUID', right_on='SessionUId', how='left')
        df_nduplicados = df_frentes_tiendas.drop_duplicates(subset=["OutletName", "SessionUId","ProductName"])
        df_nduplicados = df_nduplicados[['SessionUId', 'ProductName', 'SKU', 'BrandName', 'ProductCategory', 'SingleFacings', 'IsForeign', 'OutletName']]
        df_imperdonables = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\GRUPOS_AASS_2025_NOV.xlsx')
        df_complementario = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\GRUPOS_AASS_2025_NOV.xlsx', sheet_name = 'EST')
        df_detalle_group = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\BD_SKU_RED_DETALLE.xlsx')
        df_checkout = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\ESCRITORIO\VSCODE\PRODUCTOS CHECKOUT.xlsx', sheet_name='Hoja1')
        df_detalle_group = df_detalle_group[['Product', 'SKU', 'Product Group Definition Name']]
        #df_frentes_gruppo_sku = GRUPO DE PRODUCTO PARA CADA ITEM DE LA HOJA IR_ACTUAL (PRODUCTOS QUE SALIERON EN LA MEDICION)
        df_frentes_grupo_sku = df_nduplicados.merge(df_detalle_group[['Product', 'Product Group Definition Name']], left_on='ProductName', right_on='Product', how='left')

        df_tiendas_imp_est = pd.read_excel(r'C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\Archivos de Bruno Manuel Rázuri Bocanegra - Arca Continental\PBI-ACL-Archivos\Validador_Carga_Tiendas_Grupos\Relaciones_AASS_2025.xlsx')
        df_tiendas_imp_est = df_tiendas_imp_est[['CustomerName', 'CustomerCode', 'COMPLEMENTARIO', 'SalesOrganizationCode']].copy()
        df_tiendas_imp_est["COMPLEMENTARIO"] = df_tiendas_imp_est["COMPLEMENTARIO"].replace({"0825_EST": "NORMAL","0825_EST_EXPRESS": "EXPRESS"})
        df_frentes_grupo_previo = df_frentes_grupo_sku.merge(df_tiendas_imp_est[['CustomerName', 'CustomerCode', 'COMPLEMENTARIO']], left_on=['OutletName'], right_on=['CustomerName'],how='left')
        df_normal = df_frentes_grupo_previo[df_frentes_grupo_previo['COMPLEMENTARIO'] == 'NORMAL'].copy()
        df_normal['LLAVE'] = df_normal['OutletName'] + '+' + df_normal['SessionUId'].astype(str)
        df_express = df_frentes_grupo_previo[df_frentes_grupo_previo['COMPLEMENTARIO'] == 'EXPRESS'].copy()

        #IMPERDONABLES Y COMPLEMENTARIOS SIN EXPRESS
        #df_imperdonables_tienda_normal = df_imperdonables.merge(df_normal[['Product Group Definition Name', 'OutletName', 'LLAVE']], left_on=['0825_IMP'], right_on=['Product Group Definition Name'], how='left')
        df_imperdonables_tienda_normal = df_normal[['Product Group Definition Name', 'OutletName', 'LLAVE']].merge(df_imperdonables, left_on=['Product Group Definition Name'], right_on=['0825_IMP'], how='left')
        df_complementarios_tienda_normal = df_complementario.merge(df_normal[['Product Group Definition Name', 'OutletName', 'LLAVE']], left_on=['0825_EST'], right_on=['Product Group Definition Name'], how='left')
        df_imperdonables_tienda_normal.drop_duplicates(subset=["OutletName", "0825_IMP","LLAVE", "LLAVE"], inplace=True)
        df_complementarios_tienda_normal.drop_duplicates(subset=["OutletName", "0825_EST","LLAVE"], inplace=True)

        df_tiendas_imperdonable_n = df_imperdonables_tienda_normal['LLAVE'].unique()
        df_tiendas_complementario_n = df_complementarios_tienda_normal['OutletName'].unique()

        df_total_imperdonables_n = pd.MultiIndex.from_product(
            [df_tiendas_imperdonable_n, df_imperdonables["0825_IMP"]],
            names=["tienda", "grupo"]
        ).to_frame(index=False)

        df_total_complementario_n = pd.MultiIndex.from_product(
            [df_tiendas_complementario_n, df_complementario["0825_EST"]],
            names=["tienda", "grupo"]
        ).to_frame(index=False)

        df_faltantes_n = df_total_imperdonables_n.merge(df_imperdonables_tienda_normal,left_on=["tienda", "grupo"], right_on=['LLAVE', 'Product Group Definition Name'],how="left",indicator=True)
        df_faltantes_n = df_faltantes_n[df_faltantes_n["_merge"] == "left_only"]
        df_faltantes_n = df_faltantes_n[["tienda", "grupo"]]

        validacion_energy = df_faltantes_n['grupo'].str.startswith('SKU C-Energy', na=False)
        conteo_Energy = (df_faltantes_n[validacion_energy].groupby('tienda').size())
        eliminar_Energy = conteo_Energy[conteo_Energy <= 4].index
        df_faltantes_n = df_faltantes_n[~((df_faltantes_n['tienda'].isin(eliminar_Energy)) & (validacion_energy))]

        df_faltantes_complementario_n = df_total_complementario_n.merge(df_complementarios_tienda_normal,left_on=["tienda", "grupo"], right_on=['OutletName', 'Product Group Definition Name'],how="left",indicator=True)
        df_faltantes_complementario_n = df_faltantes_complementario_n[df_faltantes_complementario_n["_merge"] == "left_only"]
        df_faltantes_complementario_n = df_faltantes_complementario_n[["tienda", "grupo"]]
        #------------------------------------------------------------------------------------------------------------------------------
        # IMPERDONABLES Y COMPLEMENTARIOS EXPRESS

        df_imperdonables_tienda_express = df_imperdonables.merge(df_express[['Product Group Definition Name', 'OutletName']], left_on=['0825_EXPRESS'], right_on=['Product Group Definition Name'], how='left')
        df_complementarios_tienda_express = df_complementario.merge(df_express[['Product Group Definition Name', 'OutletName']], left_on=['0825_EST_EXPRESS'], right_on=['Product Group Definition Name'], how='left')
        df_imperdonables_tienda_express.drop_duplicates(subset=["OutletName", "0825_EXPRESS"], inplace=True)
        df_complementarios_tienda_express.drop_duplicates(subset=["OutletName", "0825_EST_EXPRESS"], inplace=True)

        df_tiendas_imperdonable_e = df_imperdonables_tienda_express['OutletName'].unique()
        df_tiendas_complementario_e = df_complementarios_tienda_express['OutletName'].unique()

        df_total_imperdonables_e = pd.MultiIndex.from_product(
            [df_tiendas_imperdonable_e, df_imperdonables["0825_EXPRESS"]],
            names=["tienda", "grupo"]
        ).to_frame(index=False)

        df_total_complementario_e = pd.MultiIndex.from_product(
            [df_tiendas_complementario_e, df_complementario["0825_EST_EXPRESS"]],
            names=["tienda", "grupo"]
        ).to_frame(index=False)

        df_faltantes_e = df_total_imperdonables_e.merge(df_imperdonables_tienda_express,left_on=["tienda", "grupo"], right_on=['OutletName', 'Product Group Definition Name'],how="left",indicator=True)
        df_faltantes_e = df_faltantes_e[df_faltantes_e["_merge"] == "left_only"]
        df_faltantes_e = df_faltantes_e[["tienda", "grupo"]]

        df_faltantes_complementario_e = df_total_complementario_e.merge(df_complementarios_tienda_express,left_on=["tienda", "grupo"], right_on=['OutletName', 'Product Group Definition Name'],how="left",indicator=True)
        df_faltantes_complementario_e = df_faltantes_complementario_e[df_faltantes_complementario_e["_merge"] == "left_only"]
        df_faltantes_complementario_e = df_faltantes_complementario_e[["tienda", "grupo"]]

        #-------------------------------------------------------------------------------------------------------------------------------

        #df_imperdonables_tienda_n_y_e = pd.concat([df_faltantes_n, df_faltantes_e])
        #df_complementarios_tienda_n_y_e = pd.concat([df_faltantes_complementario_n, df_faltantes_complementario_e])

        #-------------------------------------------------------------------------------------------------------------------------------

        df_metrics_session_preliminar = df_metrics.merge(df_sessions[['SessionUId', 'OutletName','OutletCode', 'SessionStartDateTime', 'QuestionText', 'AnswerValue']], left_on='SessionUID', right_on='SessionUId', how='left')
        df_metrics_session_preliminar['LLAVE'] = df_metrics_session_preliminar['OutletName'] + '+' + df_metrics_session_preliminar['SessionUId'].astype(str)
        df_metrics_tt_session_preliminar = df_metricas_tt.merge(df_sessions[['SessionUId', 'OutletName']], left_on='SessionUID', right_on='SessionUId', how='left')
        df_metrics_tt_session_preliminar['LLAVE'] = df_metrics_tt_session_preliminar['OutletName'] + '+' + df_metrics_tt_session_preliminar['SessionUId'].astype(str)

        condiciones = [
            df_metrics_tt_session_preliminar["Description"] == "OBJETIVO CABCERA",
            df_metrics_tt_session_preliminar["Description"] == "OBJETIVO ISLA + RUMA",
            df_metrics_tt_session_preliminar["Description"] == "OBJETIVO LOMO CHECKOUT",
            df_metrics_tt_session_preliminar["Description"] == "OBJETIVO OBM + MINICABECERA",
            df_metrics_tt_session_preliminar["Description"] == "OBJETIVO EDF ACL"
        ]
        valores = [1, 2, 3, 4, 5]

        df_metrics_tt_session_preliminar["Orden"] = np.select(condiciones, valores, default=9999)
        df_metrics_tt_session_preliminar = df_metrics_tt_session_preliminar[df_metrics_tt_session_preliminar['Orden'] != 9999].copy().reset_index(drop=True)
        df_metrics_session = df_metrics_session_preliminar[['ProgramArea', 'Value', 'MaxTarget', 'MaxPoints', 'Score', 'Avance', 'OutletCode', 'SessionStartDateTime', 'OutletName', 'Programa', 'SubPrograma', 'Nombre', 'QuestionText', 'AnswerValue', 'LLAVE']]
        df_metrics_tt_session = df_metrics_tt_session_preliminar[['Orden', 'ProgramArea', 'OutletName', 'Description', 'Value', 'MaxTarget', 'LLAVE']]

        #-----------------------------------------------------------------------------------------------------------------------------------
        #LISTA CHECKOUT

        ir_scenes = lista_df[4].copy()
        ir_mq = lista_df[3].copy()
        ir_actual = lista_df[0].copy()
        ir_sessions = lista_df[5].copy()
        ir_metrics = lista_df[2].copy()

        ir_scenes_frio = ir_scenes[ir_scenes['SceneType'] == 'Frio']
        ir_scenes_ir_mq = ir_scenes[['SessionUID', 'SceneUID']].merge(ir_mq[['SubSceneType', 'ProgramItemName', 'QuestionText', 'AnswerValue', 'SceneUID']], left_on = 'SceneUID', right_on = 'SceneUID', how = 'left')

        lineal_checkout = ir_scenes_ir_mq[ir_scenes_ir_mq['AnswerValue'] == 'LINEAL CHECK OUT'].copy()
        lineal_checkout_ir_actual = lineal_checkout.merge(ir_actual[['SKU', 'ProductName', 'BrandName', 'ProductCategory', 'SceneUID']], left_on = 'SceneUID', right_on = 'SceneUID', how = 'left')
        lineal_checkout_ir_actual_tienda = lineal_checkout_ir_actual.merge(ir_sessions[['SessionUId', 'OutletName', 'OutletCode']], left_on = 'SessionUID', right_on = 'SessionUId', how = 'left')
        lineal_checkout_ir_actual_tienda_cadena = lineal_checkout_ir_actual_tienda.merge(df_tiendas_imp_est[['CustomerCode', 'SalesOrganizationCode']], left_on = 'OutletCode', right_on = 'CustomerCode', how = 'left')

        #Logica cross join para obtener todos los productos por cada tienda x.x
        sesiones = lineal_checkout_ir_actual_tienda_cadena[['SessionUId', 'OutletName', 'SalesOrganizationCode']].drop_duplicates()
        base_productos = sesiones.merge(df_checkout, how="cross")
        base = base_productos[(base_productos["SalesOrganizationCode"].isin(["METRO","WONG"]) & (base_productos["Cadena"] == "TODAS")) | (~base_productos["SalesOrganizationCode"].isin(["METRO","WONG"]) & base_productos["Cadena"].isin(["TODAS","NOCENCO"]))]

        skus_nocenco = set(df_checkout.loc[df_checkout['Cadena'] == 'TODAS', 'SKU'])
        skus_todos = set(df_checkout.loc[df_checkout['Cadena'].isin(['TODAS', 'NOCENCO']), 'SKU'])
        cencosud = ['METRO', 'WONG']
        filtro = ((lineal_checkout_ir_actual_tienda_cadena['SalesOrganizationCode'].isin(cencosud) & lineal_checkout_ir_actual_tienda_cadena['SKU'].isin(skus_nocenco)) | (~lineal_checkout_ir_actual_tienda_cadena['SalesOrganizationCode'].isin(cencosud) & lineal_checkout_ir_actual_tienda_cadena['SKU'].isin(skus_todos)))

        df_productos_checkout_previo = lineal_checkout_ir_actual_tienda_cadena[filtro].copy()
        resultado = base.merge(df_productos_checkout_previo[['SessionUId','SKU', 'ProductName']], on=["SessionUId","SKU"], how="left")
        #resultado = df_productos_checkout_previo[['SessionUId', 'SKU', 'ProductName', 'OutletName', 'SalesOrganizationCode']].merge(df_checkout[['SKU', 'Grupo']], on = 'SKU', how = 'left')
        resultado['LLAVE'] = resultado['OutletName'] + '+' + resultado['SessionUId'].astype(str)

        metrica_m298 = ir_metrics[ir_metrics['ItemID'] == 'M298'].copy()
        resultado_final_previo = resultado.merge(metrica_m298[['SessionUID', 'Score']], left_on = 'SessionUId', right_on = 'SessionUID', how = 'left')
        resultado['ENCONTRADO'] = np.where(resultado["ProductName"].isna(), 0, 1)

        df_checkout_valores_finales = (resultado.groupby(['LLAVE', 'OutletName', 'Grupo'])['ENCONTRADO'].sum().reset_index(name='CANTIDAD').sort_values(by=['OutletName', 'Grupo'], ascending=True))
        #df_checkout_valores_finales = (resultado_final_previo.groupby(['LLAVE', 'OutletName', 'Score', 'Grupo', 'ProductNameCheckout'])['ENCONTRADO'].sum().reset_index(name='CANTIDAD').sort_values(by=['OutletName', 'Grupo'], ascending=False))
        #df_checkout_valores_finales = (resultado.groupby(['LLAVE', 'OutletName', 'Grupo']).size().reset_index(name='CANTIDAD').sort_values(by=['OutletName', 'Grupo'], ascending=True))
        #-----------------------------------------------------------------------------------------------------------------------------------
        #EQUIPOS ENCONTRADOS EN LINEAL DE FRIO
        Equipos_Lineal_Frio = resultado_final_previo[['LLAVE', 'OutletName', 'Score']].drop_duplicates(subset=['LLAVE']).copy()
        Equipos_Lineal_Frio['Observacion'] = 'Equipos de Frio encontrados en Lineal de Caja'
        Equipos_Lineal_Frio.rename(columns={'Score': 'Encontrado'}, inplace = True)

        #-----------------------------------------------------------------------------------------------------------------------------------
        df_metrics_session = df_metrics_session.merge(Equipos_Lineal_Frio[['LLAVE', 'Observacion', 'Encontrado']], on = 'LLAVE', how = 'left')



        df_metrics_session['Encontrado'] = (
        df_metrics_session['Encontrado']
        .fillna(0)
        .astype(int)
        )

        df_metrics_session['Observacion'] = (
        df_metrics_session['Observacion']
        .fillna('Equipos de Frio encontrados en Lineal de Frio')
        )

        reporte_kpi = generar_reportes_KPI(df_metrics_session)
        reporte_presencia = generar_reporte_presencia(df_metrics_tt_session)
        reporte_imperdonables_n = generar_reporte_faltantes(df_faltantes_n, df_total_imperdonables_n)
        reporte_checkout = generar_reporte_checkout(df_checkout_valores_finales)
        #reporte_complementario_n = generar_reporte_faltantes(df_faltantes_complementario_n, df_total_complementario_n)
        #reporte_imperdonables_e = generar_reporte_faltantes(df_faltantes_e, df_total_imperdonables_e)
        #reporte_complementario_e = generar_reporte_faltantes(df_faltantes_complementario_e, df_total_complementario_e)
        #reporte_final_aass = unir_reportes(reporte_kpi, reporte_presencia, reporte_imperdonables_n, reporte_complementario_n, reporte_imperdonables_e, reporte_complementario_e)

        reporte_final_aass = unir_reportes(reporte_kpi, reporte_presencia, reporte_imperdonables_n, reporte_checkout)

        with warnings.catch_warnings():
            warnings.simplefilter("ignore", FutureWarning)

    else:  
        print("No hay archivos en la ruta AASS...")
        
    return reporte_final_aass

if __name__ == "__main__":
    main_aass()
