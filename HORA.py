from datetime import datetime

def fecha_hora():
    ahora = datetime.now()
    fecha_str = ahora.strftime("%d.%m")
    hora = ahora.hour
    hora_str = "12.30"

    if hora >= 15 and hora < 20:
        hora_str = "15.30"
    
    if hora >=19:
        hora_str = "Cierre"
    
    return fecha_str,hora_str 

if __name__ == "__main__":
    fecha_hora()