import win32com.client
import time
import uuid
from datetime import datetime
from HORA import fecha_hora
import os

def ejecutar_flujo_validacion():

    MI_CORREO = "bbartolome@lockyasociados.com"
    DESTINATARIO_FINAL = "coordinacioncheck@lockyasociados.com"
    COPIA = "brazuri@lockyasociados.com"

    approval_id = str(uuid.uuid4())[:8]

    fecha_str, hora_str = fecha_hora()

    asunto_final = f"OT's {fecha_str} - {hora_str}PM"

    PDF_RUTAS = [
        fr"C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\ESCRITORIO\VSCODE\Reporte_OT\output\reporte_aass_{fecha_str}-{hora_str}.pdf",
        fr"C:\Users\bbartolome.DICHTER\OneDrive - Lock & Asociados\ESCRITORIO\VSCODE\Reporte_OT\output\reporte_cstores_{fecha_str}-{hora_str}.pdf"
    ]

    PDF_REPORTES = [ruta for ruta in PDF_RUTAS if os.path.exists(ruta)]

    def correo_temprano(outlook):
        mail = outlook.CreateItem(0)
        mail.To = DESTINATARIO_FINAL
        mail.Subject = asunto_final
        mail.CC = COPIA 
        mail.Display()
        firma = mail.HTMLBody
        cuerpo = """
        <p>Hola Martha,</p>

        <p>Te envio las OT’s ASSS y C-STORES con el listado de sku’s.</p>

        <p>Saludos</p>

        """

        mail.HTMLBody = cuerpo + firma

        for pdf in PDF_REPORTES:
            mail.Attachments.Add(pdf)

        mail.Send()

        print("Correo enviado(mañana)")

    def correo_tarde(outlook, namespace, ahora):
        sent_folder = namespace.GetDefaultFolder(5) #enviados
        mensajes = sent_folder.Items

        fecha_str = ahora.strftime("%d.%m")
        asunto_buscar = f"OT's {fecha_str} - 12.30PM"
        correo_original = None

        for mensaje in mensajes:
            try:
                if asunto_buscar in str(mensaje):
                    correo_original = mensaje
                    break
            except:
                continue
        
        if correo_original is None:

            mail = outlook.CreateItem(0)
            mail.To = DESTINATARIO_FINAL
            mail.Subject = f"OT's {fecha_str} - 15.30PM"
            mail.CC = COPIA 
            mail.Display()
            firma = mail.HTMLBody
            cuerpo = """
            <p>Hola Martha,</p>

            <p>Te envio las OT’s ASSS y C-STORES con el listado de sku’s.</p>

            <p>Saludos</p>

            """

            mail.HTMLBody = cuerpo + firma

            for pdf in PDF_REPORTES:
                mail.Attachments.Add(pdf)

            mail.Send()

            print("Correo enviado(tarde)_primero")

        else:
            mail = correo_original.Reply()
            mail.Subject = f"OT's {fecha_str} - 15.30PM"
            mail.CC = COPIA
            mail.To = DESTINATARIO_FINAL
            mail.Display()
            firma = mail.HTMLBody

            cuerpo = """
            <p>Hola Martha,</p>

            <p>Te envío las OT's restantes del día con el listado de sku's.</p>

            <p>Saludos,</p>
            """

            mail.HTMLBody = cuerpo + firma

            for pdf in PDF_REPORTES:
                mail.Attachments.Add(pdf)
            
            mail.Send()

            print("Correo enviado como respuesta (tarde)")

    def correo_noche(outlook, namespace, ahora):
        sent_folder = namespace.GetDefaultFolder(5) #enviados
        mensajes = sent_folder.Items

        fecha_str = ahora.strftime("%d.%m")
        asunto_buscar = f"OT's {fecha_str} - 15.30PM"
        correo_original = None

        for mensaje in mensajes:
            try:
                if asunto_buscar in str(mensaje):
                    correo_original = mensaje
                    break
            except:
                continue
        
        if correo_original is None:

            mail = outlook.CreateItem(0)
            mail.To = DESTINATARIO_FINAL
            mail.Subject = f"OT's {fecha_str} - 20.00PM"
            mail.CC = COPIA 
            mail.Display()
            firma = mail.HTMLBody
            cuerpo = """
            <p>Hola Martha,</p>

            <p>Te envio las OT’s ASSS y C-STORES con el listado de sku’s.</p>

            <p>Saludos</p>

            """

            mail.HTMLBody = cuerpo + firma

            for pdf in PDF_REPORTES:
                mail.Attachments.Add(pdf)

            mail.Send()

            print("Correo enviado(noche)_primero")

        else:
            mail = correo_original.Reply()
            mail.Subject = f"OT's {fecha_str} - 20.00PM"
            mail.CC = COPIA
            mail.To = DESTINATARIO_FINAL
            mail.Display()
            firma = mail.HTMLBody

            cuerpo = """
            <p>Hola Martha,</p>

            <p>Te envío las OT's al cierre del día con el listado de sku's.</p>

            <p>Saludos,</p>
            """

            mail.HTMLBody = cuerpo + firma

            for pdf in PDF_REPORTES:
                mail.Attachments.Add(pdf)
            
            mail.Send()

            print("Correo enviado como respuesta (noche)")
        
    def enviar_correo_validacion():

        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)

        mail.To = MI_CORREO
        #mail.Subject = f"VALIDACION REPORTES [{approval_id}]"
        mail.Subject = f"VALIDACION REPORTES OTS"

        body = f""" Hola Benjamin,

        Los reportes fueron generados.

        Por favor revisa los PDFs adjuntos.

        Para aprobar responde este correo con:

        OK

        Para cancelar responde con:

        NO

        ID de validación: {approval_id}

        Saludos
        """

        mail.Body = body

        for pdf in PDF_REPORTES:
            mail.Attachments.Add(pdf)

        mail.Send()

        print("Correo de validación enviado")


    def revisar_respuesta():

        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")

        inbox = namespace.GetDefaultFolder(6) #Bandeja de entrada
        mensajes = inbox.Items

        for mensaje in mensajes:

            try:

                asunto = mensaje.Subject

                #if f"RE: VALIDACION REPORTES [{approval_id}]" in asunto:
                if f"RE: VALIDACION REPORTES OTS" in asunto.upper():

                    cuerpo = mensaje.Body.lower()

                    if "ok" in cuerpo:
                        return "aprobado"

                    if "no" in cuerpo:
                        return "rechazado"

            except:
                continue

        return "pendiente"


    def enviar_correo_final():

        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")

        ahora = datetime.now()
        hora_actual = ahora.hour
        minuto_actual = ahora.minute

        es_tarde = (hora_actual > 15) or (hora_actual == 15 and minuto_actual >= 30)
        es_noche = (hora_actual >= 20)

        if es_noche:
            correo_noche(outlook, namespace, ahora)
        elif es_tarde:
            correo_tarde(outlook, namespace, ahora)
        else:
            correo_temprano(outlook)

    def eliminar_correos_validacion():

        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")

        carpetas = [
            namespace.GetDefaultFolder(6),  # Inbox
            namespace.GetDefaultFolder(5)   # Sent Items
        ]

        eliminados = 0

        for carpeta in carpetas:

            mensajes = carpeta.Items

            for mensaje in list(mensajes):

                try:

                    asunto = mensaje.Subject

                    if "VALIDACION REPORTES OTS" in asunto.upper():

                        mensaje.Delete()
                        eliminados += 1

                except:
                    continue

        print(f"Correos eliminados: {eliminados}")


    #def ejecutar_flujo_validacion():

        # enviar_correo_validacion()

        # print("Esperando aprobación...")

        # while True:

        #     estado = revisar_respuesta()

        #     if estado == "aprobado":
        #         print("Reporte aprobado")
        #         enviar_correo_final()
        #         eliminar_correos_validacion()
        #         break

        #     if estado == "rechazado":
        #         print("Proceso cancelado")
        #         eliminar_correos_validacion()
        #         break

        #     time.sleep(60)
    enviar_correo_final()


if __name__ == "__main__":
    ejecutar_flujo_validacion()