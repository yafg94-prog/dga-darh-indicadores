import requests
import json
import pandas as pd
import time
from datetime import datetime

URL_API = "https://consulta-expedientes.mop.gob.cl/api/v1/results/get_detalle_solicitud"

def consultar_api(codigo):
    try:
        # Hacemos la consulta directa a la API (Mucho más rápido que la web)
        response = requests.get(URL_API, params={"cod_expediente_solicitud": codigo}, timeout=15)
        
        if response.status_code == 200:
            data = response.json()
            # Validar que el JSON traiga datos (según tu informe, viene en 'detalle')
            if not data or 'detalle' not in data or not data['detalle']:
                return {"codigo": codigo, "estado": "No Encontrado", "fecha_ingreso": "", "tipo": codigo.split('-')[0]}
            
            detalle = data['detalle']
            
            # Extraer datos clave según la Minuta DARH
            estado = detalle.get('EstadoActual', 'Desconocido')
            fecha_ingreso = detalle.get('FechaIngresoDGA', '') 
            tipo = codigo.split('-')[0] # Ej: ND, VPC, etc.
            
            # Calcular años de residencia (para el indicador de >2 años)
            anios_residencia = 0
            if fecha_ingreso:
                try:
                    fecha_dt = datetime.strptime(fecha_ingreso.split('T')[0], '%Y-%m-%d')
                    anios_residencia = (datetime.now() - fecha_dt).days // 365
                except:
                    pass

            return {
                "codigo": codigo,
                "estado": estado,
                "fecha_ingreso": fecha_ingreso,
                "tipo": tipo,
                "anios_residencia": anios_residencia
            }
        else:
            return {"codigo": codigo, "estado": "Error HTTP", "fecha_ingreso": "", "tipo": "Error"}
            
    except Exception as e:
        print(f"Error con {codigo}: {e}")
        return {"codigo": codigo, "estado": "Error Conexion", "fecha_ingreso": "", "tipo": "Error"}

def generar_indicadores():
    print("Iniciando extracción desde la API del MOP...")
    
    try:
        df = pd.read_excel('datos_darh.xlsx')
        # Aseguramos leer la columna exacta
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"Error leyendo el Excel: {e}")
        return

    resultados = []
    
    for cod in lista_codigos:
        print(f"Consultando API: {cod}")
        res = consultar_api(cod)
        resultados.append(res)
        time.sleep(0.5) # Pausa corta, la API es más rápida y tolerante
        
    # Calcular estadísticas para la Meta DARH
    total = len(resultados)
    # Consideramos resueltos si el estado indica que terminó su tramitación
    resueltos = sum(1 for r in resultados if r['estado'] in ["Aprobada", "Denegada", "Desistida", "Rechaza Recurso", "Terminado"])
    pendientes = total - resueltos
    
    # Contar por tipo (ND, VPC, etc.)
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
    
    print("¡Datos de la API guardados en indicadores.json!")

if __name__ == "__main__":
    generar_indicadores()
