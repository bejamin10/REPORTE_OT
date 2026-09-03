import requests
from dotenv import load_dotenv
import os
import base64
from datetime import datetime
from HORA import fecha_hora
import os
import pandas as pd

def ejecutar_flujo_validacion():

    directorio_actual = os.path.dirname(os.path.abspath(__file__))
    ruta_env = os.path.join(directorio_actual, '..', 'AutoDescargaChunk', 'credenciales.env')
    load_dotenv(dotenv_path=ruta_env)

    CLIENT_ID = os.getenv('client_id_correos_actualizado')
    CLIENT_SECRET = os.getenv('client_secret_correos_actualizado')
    TENANT_ID = os.getenv('tenant_id_correos_actualizado')

    MI_CORREO = "anuncioslock@lockyasociados.onmicrosoft.com"
    DESTINATARIO_FINAL = "doarpentrutine08@hotmail.com"
    COPIA = "brazuri@lockyasociados.com"

    fecha_str, hora_str = fecha_hora()

    tipo_envio = {"pimer_envio"}

    def obtener_token():
        url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"

        data = {
            "grant_type": "client_credentials",
            "client_id": CLIENT_ID,
            "client_secret": CLIENT_SECRET,
            "scope": "https://graph.microsoft.com/.default"
        }

        response = requests.post(url, data=data)
        token = response.json().get("access_token")

        if not token:
            raise Exception("No se pudo obtener token")

        return token

    def enviar_correo(token, asunto, cuerpo_html, destinatario, copia, pdf_rutas):
    
        url = f"https://graph.microsoft.com/v1.0/users/{MI_CORREO}/sendMail"
        #url = f"https://graph.microsoft.com/v1.0/me/sendMail"
    
        attachments = []
    
        for ruta in pdf_rutas:
            with open(ruta, "rb") as f:
                contenido = base64.b64encode(f.read()).decode("utf-8")
    
            attachments.append({
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": os.path.basename(ruta),
                "contentType": "application/pdf",
                "contentBytes": contenido
            })
    
        body = {
            "message": {
                "subject": asunto,
                "body": {
                    "contentType": "HTML",
                    "content": cuerpo_html
                },
    
                "from": {
                    "emailAddress": {
                        "address": "anuncioslock@lockyasociados.com"
                    }
                },
    
                "toRecipients": [
                    {"emailAddress": {"address": destinatario}}
                ],
                "ccRecipients": [
                    {"emailAddress": {"address": copia}}
                ],
                "attachments": attachments
            },
            "saveToSentItems": True
        }
    
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json"
        }
    
        res = requests.post(url, headers=headers, json=body)
    
        print("ENVIO:", res.status_code, res.text)
    
        requests.post(
            "https://ntfy.sh/envio_correo",
            data=str(res.status_code) + "\nSe envio el correo con asunto: " + asunto,
            timeout=10
        )


    def buscar_correo_enviados(token, asunto_buscar):

        url = f"https://graph.microsoft.com/v1.0/users/{MI_CORREO}/mailFolders/SentItems/messages?$top=50"

        headers = {"Authorization": f"Bearer {token}"}

        res = requests.get(url, headers=headers)
        data = res.json()

        for msg in data.get("value", []):
            if asunto_buscar in msg.get("subject", ""):
                return msg["id"]
                #return msg
        return None

    #DEJADO DE USAR POR SOBRECOMPLEJIDAD
    # def responder_correo(token, message_id, nuevo_asunto, cuerpo_html, copia, destinatario, pdf_rutas):

    #     url = f"https://graph.microsoft.com/v1.0/users/{MI_CORREO}/messages/{message_id}/reply"

    #     attachments = []

    #     for ruta in pdf_rutas:
    #         with open(ruta, "rb") as f:
    #             contenido = base64.b64encode(f.read()).decode("utf-8")

    #         attachments.append({
    #             "@odata.type": "#microsoft.graph.fileAttachment",
    #             "name": os.path.basename(ruta),
    #             "contentType": "application/pdf",
    #             "contentBytes": contenido
    #         })


    #     body = {
    #         "message": {
    #             "subject": nuevo_asunto,
    #             "body": {
    #                 "contentType": "HTML",
    #                 "content": cuerpo_html
    #             },
    #             "toRecipients": [
    #                 {"emailAddress": {"address": destinatario}}
    #             ],
    #             "ccRecipients": [
    #                 {"emailAddress": {"address": copia}}
    #             ],
    #             "attachments": attachments 
    #         }
    #     }

    #     headers = {
    #         "Authorization": f"Bearer {token}",
    #         "Content-Type": "application/json"
    #     }

    #     res = requests.post(url, headers=headers, json=body)

    #     print("REPLY:", res.status_code, res.text)



    def flujo_envio():

        token = obtener_token()

        ahora = datetime.now()
        hora_actual = ahora.hour
        minuto_actual = ahora.minute

        PDF_RUTAS = [
        fr"C:\Users\bbartolome.DICHTER.000\OneDrive - Lock & Asociados\ESCRITORIO\VSCODE\Reporte_OT\output\reporte_aass_{fecha_str}-{hora_str}.pdf",
        fr"C:\Users\bbartolome.DICHTER.000\OneDrive - Lock & Asociados\ESCRITORIO\VSCODE\Reporte_OT\output\reporte_cstores_{fecha_str}-{hora_str}.pdf"
        ]

        PDF_REPORTES = [ruta for ruta in PDF_RUTAS if os.path.exists(ruta)]

        es_tarde = (hora_actual >= 15 and hora_actual < 19) or (hora_actual == 15 and minuto_actual >= 30)
        es_noche = hora_actual >= 19

        cuerpo = """
        <p>Hola Martha,</p>

        <p>Te envio las OT’s ASSS y C-STORES con el listado de sku’s.</p>

        <p>Saludos</p>

        """

        if es_noche:
            cuerpo = """
            <p>Hola Martha,</p>

            <p>Te envío las OT's al cierre del día con el listado de sku's.</p>

            <p>Saludos,</p>
            """
            asunto_buscar = f"OT's {fecha_str} - 15.30PM"
            nuevo_asunto = f"OT's {fecha_str} - Cierre"

        elif es_tarde:

            try:
                incompletos_AASS = pd.read_excel(r'C:\Users\bbartolome.DICHTER.000\OneDrive - Lock & Asociados\ESCRITORIO\VSCODE\Session Incomplete\INCOMPLETOS_AUTOSERVICIO.xlsx')

                tabla_AASS_html = incompletos_AASS.to_html(
                    index=False,
                    border=1,
                    justify='left'
                )

            except Exception as e:
                #print("Error al leer archivos de incompletos o generar tablas HTML:", e)
                tabla_AASS_html = "<p>No se está midiendo AASS.</p>"

            try:
                incompletos_CSTORE = pd.read_excel(r'C:\Users\bbartolome.DICHTER.000\OneDrive - Lock & Asociados\ESCRITORIO\VSCODE\Session Incomplete\INCOMPLETOS_C-STORE.xlsx')

                tabla_CSTORE_html = incompletos_CSTORE.to_html(
                    index=False,
                    border=1,
                    justify='left'
                )
            except Exception as e:
                #print("Error al leer archivos de incompletos o generar tablas HTML:", e)
                tabla_CSTORE_html = "<p>No se está midiendo C-STORE.</p>"
            

            cuerpo = f"""
            <p>Hola Martha,</p>

            <p>Te envío las OT's restantes del día con el listado de sku's.</p>

            <li>Tiendas faltantes en AASS</li>

            {tabla_AASS_html}

            <li>Tiendas faltantes en C-STORE</li>

            {tabla_CSTORE_html}

            <p>Saludos,</p>
            """
            asunto_buscar = f"OT's {fecha_str} - 12.30PM"
            nuevo_asunto = f"OT's {fecha_str} - 15.30PM"

        else:
            nuevo_asunto = f"OT's {fecha_str} - 12.30PM"



        if not es_tarde and not es_noche:
            enviar_correo(token, nuevo_asunto, cuerpo, DESTINATARIO_FINAL, COPIA, PDF_REPORTES)

        else:
            msg_id = buscar_correo_enviados(token, asunto_buscar)
            
            if msg_id and es_tarde:
                enviar_correo(token, nuevo_asunto, cuerpo, DESTINATARIO_FINAL, COPIA, PDF_REPORTES)
            elif msg_id and es_noche:
                enviar_correo(token, nuevo_asunto, cuerpo, DESTINATARIO_FINAL, COPIA,PDF_REPORTES)
            else:
                enviar_correo(token, nuevo_asunto, cuerpo, DESTINATARIO_FINAL, COPIA, PDF_REPORTES)

    flujo_envio()

if __name__ == "__main__":
    ejecutar_flujo_validacion()

