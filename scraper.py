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
                return None
            
            detalle = data['detalle']
            
            # Extraer datos clave
            estado = str(detalle.get('SolEstado', '')).strip()
            fecha_str = str(detalle.get('FechIngDGA', ''))
            solicitante = str(detalle.get('SolSolicitante', '')).lower()
            
            anio = 0
            if fecha_str and len(fecha_str) >= 4:
                try: anio = int(fecha_str[:4])
                except: pass

            partes = codigo.split('-')
            tipo = partes[0] if len(partes) > 0 else 'Desconocido'
            region = int(partes[1][:2]) if len(partes) > 1 else 0

            return {"tipo": tipo, "estado": estado, "anio": anio, "region": region, "solicitante": solicitante}
            
    except Exception:
        return None

def generar_indicadores():
    print("Iniciando extracción y cálculo de indicadores...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "total_consultados": 0, "resueltos": 0, "pendientes": 0,
        "componentes": { "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, "c5_recepcion": 0, "c6_transitorio": 0, "c7_admisibilidad": 0, "c8_perfeccionamiento": 0 },
        "por_tipo": {}, "por_region": {}
    }
    
    estados_resueltos = ["Aprobada", "Aprobado", "Denegada", "Denegado", "Desistida", "Desistido", "Rechaza Recurso", "Terminado", "Totalmente Tramitado"]

    for i, cod in enumerate(lista_codigos):
        if i % 50 == 0: print(f"Procesando {i} de {len(lista_codigos)}...")
        
        res = consultar_api(cod)
        if not res: continue
        
        stats["total_consultados"] += 1
        tipo, region, anio, estado, solicitante = res["tipo"], res["region"], res["anio"], res["estado"], res["solicitante"]
        
        stats["por_tipo"][tipo] = stats["por_tipo"].get(tipo, 0) + 1
        
        # Preparar diccionario regional
        if region not in stats["por_region"]:
            stats["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0, "Recep": 0, "4/6T": 0, "Admis": 0, "Perfec": 0}
        
        # Lógica de Resolución
        es_resuelto = any(e.lower() in estado.lower() for e in estados_resueltos)
        
        if es_resuelto:
            stats["resueltos"] += 1
            
            # Componente 1: t > 2 años (Ingreso anterior a 2024)
            if tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"] and anio > 2000 and anio < 2024:
                stats["componentes"]["c1_t2anios"] += 1
                stats["por_region"][region]["t>2"] += 1
                
            # Componente 2: SSR (Buscamos palabras clave en el solicitante)
            if any(x in solicitante for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval"]):
                stats["componentes"]["c2_ssr"] += 1
                stats["por_region"][region]["SSR"] += 1
                
            # Componente 3: Volumen (Ingreso 2024 en adelante)
            if tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"] and anio >= 2024:
                stats["componentes"]["c3_volumen"] += 1
                stats["por_region"][region]["Volumen"] += 1
                
            # Componente 4: Obras (VP y VC)
            if tipo in ["VP", "VC"]:
                stats["componentes"]["c4_obras"] += 1
                stats["por_region"][region]["Obras"] += 1
                
            # Componente 5, 6, 7, 8 (Requieren lógica extra basada en tipo o palabras clave)
            if tipo == "VP" and "recep" in solicitante: # Ejemplo de recepción
                stats["componentes"]["c5_recepcion"] += 1
                stats["por_region"][region]["Recep"] += 1
            if "transitorio" in solicitante or tipo == "VT": # Ejemplo simplificado
                stats["componentes"]["c6_transitorio"] += 1
                stats["por_region"][region]["4/6T"] += 1
        else:
            stats["pendientes"] += 1
            
        # Sumar total por región
        stats["por_region"][region]["Total"] = stats["por_region"][region]["t>2"] + stats["por_region"][region]["SSR"] + stats["por_region"][region]["Volumen"] + stats["por_region"][region]["Obras"]

        time.sleep(0.2) 
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado!")

if __name__ == "__main__":
    generar_indicadores()
