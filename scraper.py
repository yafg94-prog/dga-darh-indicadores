import requests
import json
import pandas as pd
import time
from datetime import datetime

URL_API = "https://consulta-expedientes.mop.gob.cl/api/v1/results/get_detalle_solicitud"

def consultar_api(codigo):
    try:
        response = requests.get(URL_API, params={"cod_expediente_solicitud": codigo}, timeout=15)
        
        if response.status_code == 200:
            data = response.json()
            if not data or 'detalle' not in data or not data['detalle']:
                return {"codigo": codigo, "estado": "No Encontrado", "fecha_ingreso": "", "tipo": codigo.split('-')[0]}
            
            detalle = data['detalle']
            estado = detalle.get('EstadoActual', 'Desconocido')
            fecha_ingreso = detalle.get('FechaIngresoDGA', '') 
            tipo = codigo.split('-')[0]
            
            return {
                "codigo": codigo,
                "estado": estado,
                "fecha_ingreso": fecha_ingreso,
                "tipo": tipo
            }
        else:
            return {"codigo": codigo, "estado": "Error HTTP", "fecha_ingreso": "", "tipo": "Error"}
            
    except Exception as e:
        print(f"Error con {codigo}: {e}")
        return {"codigo": codigo, "estado": "Error Conexion", "fecha_ingreso": "", "tipo": "Error"}

def generar_indicadores():
    print("Iniciando extracción desde la API del MOP...")
    
    try:
        # Aquí busca el archivo con el nombre corregido
        df = pd.read_excel('datos_darh.xlsx')
        # Aquí busca la columna exacta que tiene tu Excel
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"ERROR FATAL leyendo el Excel: {e}")
        return

    resultados = []
    print(f"Se encontraron {len(lista_codigos)} expedientes para consultar.")
    
    for i, cod in enumerate(lista_codigos):
        if i % 50 == 0:
            print(f"Procesando {i+1} de {len(lista_codigos)}...")
        
        res = consultar_api(cod)
        resultados.append(res)
        time.sleep(0.3) # Pausa para no saturar la API
        
    # Calcular estadísticas
    total = len(resultados)
    resueltos = sum(1 for r in resultados if r['estado'] in ["Aprobada", "Denegada", "Desistida", "Rechaza Recurso", "Terminado", "Aprobado"])
    pendientes = total - resueltos
    
    conteo_tipos = {}
    for r in resultados:
        t = r['tipo']
        conteo_tipos[t] = conteo_tipos.get(t, 0) + 1

    resumen = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "totales": {
            "expedientes_consultados": total,
            "resueltos": resueltos,
            "pendientes": pendientes
        },
        "por_tipo": conteo_tipos,
        "detalle": resultados
    }
    
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(resumen, f, ensure_ascii=False, indent=4)
    
    print("¡Proceso terminado y guardado en indicadores.json!")

if __name__ == "__main__":
    generar_indicadores()
