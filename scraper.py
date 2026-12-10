# scraper.py (Versión base - Deberás ajustar los selectores HTML según el F12)
import requests
from bs4 import BeautifulSoup
import json
import pandas as pd
import time
import re

URL_PORTAL = "https://consulta-expedientes.mop.gob.cl/"

def consultar_expediente(session, codigo_expediente):
    try:
        # 1. Obtener la página principal para capturar el ViewState
        response = session.get(URL_PORTAL, timeout=15)
        soup = BeautifulSoup(response.text, 'html.parser')
        
        # Extraer el token oculto de JSF
        view_state = soup.find('input', {'name': 'javax.faces.ViewState'})['value']
        
        # 2. Construir el payload (Debes inspeccionar el formulario real con F12)
        # Estos nombres de campos son un ejemplo, ajústalos a los del MOP
        payload = {
            'formBusqueda:txtCodigo': codigo_expediente,
            'formBusqueda:btnBuscar': 'Buscar',
            'javax.faces.ViewState': view_state
        }
        
        # 3. Enviar la consulta
        res = session.post(URL_PORTAL, data=payload, timeout=15)
        soup_res = BeautifulSoup(res.text, 'html.parser')
        
        # 4. Extraer datos (Ajusta estos selectores con F12)
        # Ejemplo: buscar el estado y el tipo en la tabla de resultados
        estado = "Desconocido"
        tipo = "Desconocido"
        
        # Lógica de ejemplo (debes adaptarla a la estructura HTML real del MOP)
        tabla = soup_res.find('table', {'id': 'formBusqueda:tablaResultados'}) 
        if tabla:
            # ... parsear filas ...
            pass 
            
        return {"codigo": codigo_expediente, "estado": estado, "tipo": tipo}
        
    except Exception as e:
        print(f"Error consultando {codigo_expediente}: {e}")
        return None

def generar_indicadores():
    # Lee tu Excel con la lista de códigos de expediente (F7)
    # df = pd.read_excel('ruta_a_tu_excel.xlsx')
    # lista_codigos = df['CODIGO_EXPEDIENTE'].tolist()
    
    # Lista de prueba (reemplázala por la lectura del Excel)
    lista_codigos = ["ND-0203-183", "ND-0203-184"] 
    
    session = requests.Session()
    resultados = []
    
    for cod in lista_codigos:
        data = consultar_expediente(session, cod)
        if data:
            resultados.append(data)
        time.sleep(2) # Pausa para no saturar el servidor del MOP
        
    # Calcular estadísticas según la Minuta DARH
    total = len(resultados)
    resueltos = sum(1 for r in resultados if r['estado'] == "Totalmente Tramitado")
    pendientes = total - resueltos
    
    resumen = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "totales": {
            "expedientes_consultados": total,
            "resueltos": resueltos,
            "pendientes": pendientes
        },
        "detalle": resultados
    }
    
    # Guardar en JSON para el dashboard
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(resumen, f, ensure_ascii=False, indent=4)

if __name__ == "__main__":
    generar_indicadores()
