import requests
import json
import pandas as pd
import time
from datetime import datetime

URL_API = "https://consulta-expedientes.mop.gob.cl/api/v1/results/get_detalle_solicitud"

# DISFRAZ DE NAVEGADOR (Headers)
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "es-ES,es;q=0.9,en;q=0.8",
    "Referer": "https://consulta-expedientes.mop.gob.cl/",
    "Connection": "keep-alive"
}

def consultar_api(codigo):
    try:
        # Usamos headers y timeout para evitar que se pegue
        response = requests.get(URL_API, params={"cod_expediente_solicitud": codigo}, headers=HEADERS, timeout=10)
        
        if response.status_code == 200:
            data = response.json()
            
            # DEBUG: Imprimir la primera consulta para ver qué devuelve el MOP
            # Si estás revisando los logs en GitHub, esto te mostrará la verdad.
            # print(f"DEBUG {codigo}: {data}") 

            if not data or 'detalle' not in data or not data['detalle']:
                return {"estado": "No Encontrado", "anio": 0, "region": 0, "solicitante": ""}
            
            detalle = data['detalle']
            
            # Buscar el estado (probando varias opciones por si acaso)
            estado = str(detalle.get('SolEstado', detalle.get('Estado', detalle.get('EstadoActual', 'Desconocido')))).strip()
            fecha_str = str(detalle.get('FechIngDGA', detalle.get('FechaIngresoDGA', '')))
            solicitante = str(detalle.get('SolSolicitante', detalle.get('Solicitante', ''))).lower()
            
            anio = 0
            if fecha_str and len(fecha_str) >= 4:
                try: anio = int(fecha_str[:4])
                except: pass

            partes = codigo.split('-')
            tipo = partes[0] if len(partes) > 0 else 'Desconocido'
            region = int(partes[1][:2]) if len(partes) > 1 else 0

            return {"tipo": tipo, "estado": estado, "anio": anio, "region": region, "solicitante": solicitante}
        else:
            return {"estado": f"Error {response.status_code}", "anio": 0, "region": 0, "solicitante": ""}
            
    except Exception as e:
        print(f"Error con {codigo}: {e}")
        return {"estado": "Error Conexion", "anio": 0, "region": 0, "solicitante": ""}

def generar_indicadores():
    print("Iniciando extracción masiva con headers...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "total_consultados": 0, "resueltos": 0, "pendientes": 0,
        "componentes": { "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0 },
        "por_tipo": {}, "por_region": {}
    }
    
    estados_resueltos = ["Aprobada", "Aprobado", "Denegada", "Denegado", "Desistida", "Desistido", "Rechaza Recurso", "Terminado", "Totalmente Tramitado"]

    for i, cod in enumerate(lista_codigos):
        if i % 10 == 0: print(f"Procesando {i} de {len(lista_codigos)}...")
        
        res = consultar_api(cod)
        
        # Si la API falló por completo, saltamos al siguiente
        if res["estado"] in ["Error HTTP", "Error Conexion"]:
            continue
            
        stats["total_consultados"] += 1
        tipo, region, anio, estado, solicitante = res["tipo"], res["region"], res["anio"], res["estado"], res["solicitante"]
        
        stats["por_tipo"][tipo] = stats["por_tipo"].get(tipo, 0) + 1
        
        if region not in stats["por_region"]:
            stats["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0, "Recep": 0, "4/6T": 0, "Admis": 0, "Perfec": 0}
        
        # Verificamos si está resuelto
        es_resuelto = any(e.lower() in estado.lower() for e in estados_resueltos)
        
        if es_resuelto:
            stats["resueltos"] += 1
            
            if tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"] and anio > 2000 and anio < 2024:
                stats["componentes"]["c1_t2anios"] += 1
                stats["por_region"][region]["t>2"] += 1
                
            if any(x in solicitante for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval"]):
                stats["componentes"]["c2_ssr"] += 1
                stats["por_region"][region]["SSR"] += 1
                
            if tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"] and anio >= 2024:
                stats["componentes"]["c3_volumen"] += 1
                stats["por_region"][region]["Volumen"] += 1
                
            if tipo in ["VP", "VC"]:
                stats["componentes"]["c4_obras"] += 1
                stats["por_region"][region]["Obras"] += 1
        else:
            stats["pendientes"] += 1
            
        stats["por_region"][region]["Total"] = stats["por_region"][region]["t>2"] + stats["por_region"][region]["SSR"] + stats["por_region"][region]["Volumen"] + stats["por_region"][region]["Obras"]

        time.sleep(0.3) # Un poco más de pausa para no alertar al servidor
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado!")

if __name__ == "__main__":
    generar_indicadores()
