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
                return {"estado": "No Encontrado", "anio": 0}
            
            detalle = data['detalle']
            
            # Buscador inteligente de Estado (prueba varios nombres posibles)
            estado = detalle.get('EstadoActual') or detalle.get('Estado') or detalle.get('estado_tramitacion') or detalle.get('Estado_tramitacion') or 'Desconocido'
            
            # Buscador inteligente de Fecha
            fecha = detalle.get('FechaIngresoDGA') or detalle.get('Fecha_Ingreso') or detalle.get('FechaIngreso') or ''
            
            anio = 0
            if fecha:
                try:
                    # Extrae el año de la fecha (ej: 2022-08-20T00:00:00)
                    anio = int(str(fecha)[:4])
                except:
                    pass

            return {"estado": str(estado).strip(), "anio": anio}
        else:
            return {"estado": "Error HTTP", "anio": 0}
            
    except Exception as e:
        return {"estado": "Error Conexion", "anio": 0}

def generar_indicadores():
    print("Iniciando extracción masiva...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    # Diccionario de indicadores según Minuta DARH
    stats = {
        "total_consultados": 0,
        "resueltos": 0,
        "pendientes": 0,
        "comp_1_mas_2_anios": 0, # ND, NR, VF, VPC, VT, UA, NE, VUC > 2 años
        "comp_3_volumen_2024_2026": 0, # Ingresados 2024-2026
        "comp_4_obras_VP_VC": 0, # VP y VC
        "por_tipo": {}
    }
    
    estados_resueltos = ["Aprobada", "Aprobado", "Denegada", "Denegado", "Desistida", "Desistido", "Rechaza Recurso", "Terminado", "Totalmente Tramitado"]

    for i, cod in enumerate(lista_codigos):
        if i % 100 == 0: print(f"Procesando {i} de {len(lista_codigos)}...")
        
        res = consultar_api(cod)
        stats["total_consultados"] += 1
        
        tipo = cod.split('-')[0]
        stats["por_tipo"][tipo] = stats["por_tipo"].get(tipo, 0) + 1
        
        es_resuelto = any(e in res["estado"] for e in estados_resueltos)
        
        if es_resuelto:
            stats["resueltos"] += 1
            
            # Clasificación Minuta DARH
            if tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"]:
                if res["anio"] < 2024 and res["anio"] > 2000:
                    stats["comp_1_mas_2_anios"] += 1
                elif res["anio"] >= 2024:
                    stats["comp_3_volumen_2024_2026"] += 1
            
            if tipo in ["VP", "VC"]:
                stats["comp_4_obras_VP_VC"] += 1
        else:
            stats["pendientes"] += 1
            
        time.sleep(0.2) # Pausa para no saturar el MOP
        
    stats["fecha_actualizacion"] = time.strftime("%Y-%m-%d %H:%M:%S")
    
    # Guardamos SOLO los totales. Sin el detalle gigante. (Pesa menos de 1KB)
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    
    print("¡Proceso terminado!")

if __name__ == "__main__":
    generar_indicadores()
