import requests
import json
import pandas as pd
import time
from datetime import datetime

URL_API = "https://consulta-expedientes.mop.gob.cl/api/v1/results/get_detalle_solicitud"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://consulta-expedientes.mop.gob.cl/"
}

def consultar_api(codigo):
    try:
        response = requests.get(URL_API, params={"cod_expediente_solicitud": codigo}, headers=HEADERS, timeout=15)
        if response.status_code == 200:
            data = response.json()
            if not data or 'detalle' not in data or not data['detalle']:
                return None
            
            detalle = data['detalle']
            
            # 1. Datos básicos
            estado = str(detalle.get('SituacionActual', 'Desconocido')).strip()
            fecha_ingreso_str = str(detalle.get('ExpFechReceDga') or detalle.get('ExpFechIniGobe') or '')
            
            # 2. ¡LA CLAVE! Fecha de Resolución (RdaFechRes o Fecha Documento)
            fecha_resolucion_str = str(detalle.get('RdaFechRes') or detalle.get('FechDocumento') or '')
            
            # 3. Solicitante
            solicitantes = detalle.get('listaSolicitantes', [])
            solicitante_nombre = str(solicitantes[0].get('NombreSolicitante', '')).lower() if solicitantes else ""
            
            # 4. Calcular Años
            anio_ingreso = int(fecha_ingreso_str[:4]) if len(fecha_ingreso_str) >= 4 else 0
            anio_resolucion = int(fecha_resolucion_str[:4]) if len(fecha_resolucion_str) >= 4 else 0

            # 5. Tipo y Región
            partes = codigo.split('-')
            tipo = partes[0] if len(partes) > 0 else 'Desconocido'
            region = int(partes[1][:2]) if len(partes) > 1 else 0

            return {
                "tipo": tipo, "estado": estado, "anio_ingreso": anio_ingreso, 
                "anio_resolucion": anio_resolucion, "region": region, "solicitante": solicitante_nombre
            }
    except Exception:
        return None

def generar_indicadores():
    print("Iniciando extracción calibrada al Excel DARH...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "r1_cdc": { 
            "meta_anual": 9550,
            "resueltos_2026": 0, 
            "total_consultados": 0, 
            "pendientes": 0, 
            "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, 
            "por_region": {} 
        }
    }
    
    estados_resueltos = ["aprobada", "aprobado", "denegada", "denegado", "desistida", "desistido", "rechaza recurso", "terminado", "totalmente tramitado"]

    for i, cod in enumerate(lista_codigos):
        if i % 50 == 0: print(f"Procesando {i} de {len(lista_codigos)}...")
        
        res = consultar_api(cod)
        if not res: continue
            
        tipo, region = res["tipo"], res["region"]
        anio_in, anio_res = res["anio_ingreso"], res["anio_resolucion"]
        estado_lower = res["estado"].lower()
        es_resuelto = any(e in estado_lower for e in estados_resueltos)

        stats["r1_cdc"]["total_consultados"] += 1
        
        # Inicializar región
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}
        
        if es_resuelto:
            # EL INDICADOR PRINCIPAL: Solo cuenta si se resolvió en 2026
            if anio_res == 2026:
                stats["r1_cdc"]["resueltos_2026"] += 1

            # CLASIFICACIÓN SEGÚN COLUMNA "META" DEL EXCEL
            categoria_meta = ""
            
            if tipo in ["VP", "VC"]:
                categoria_meta = "Obras"
                stats["r1_cdc"]["c4_obras"] += 1
                stats["r1_cdc"]["por_region"][region]["Obras"] += 1
                
            elif any(x in res["solicitante"] for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval"]):
                categoria_meta = "SSR"
                stats["r1_cdc"]["c2_ssr"] += 1
                stats["r1_cdc"]["por_region"][region]["SSR"] += 1
                
            elif tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"]:
                if anio_in < 2024: # Según tu Excel: < 2 AÑOS
                    categoria_meta = "< 2 AÑOS"
                    stats["r1_cdc"]["c1_t2anios"] += 1
                    stats["r1_cdc"]["por_region"][region]["t>2"] += 1
                else: # Según tu Excel: VOLUMEN (2024 en adelante)
                    categoria_meta = "VOLUMEN"
                    stats["r1_cdc"]["c3_volumen"] += 1
                    stats["r1_cdc"]["por_region"][region]["Volumen"] += 1
            
        else:
            stats["r1_cdc"]["pendientes"] += 1
            
        # Total Regional
        stats["r1_cdc"]["por_region"][region]["Total"] = sum([
            stats["r1_cdc"]["por_region"][region]["t>2"], 
            stats["r1_cdc"]["por_region"][region]["SSR"], 
            stats["r1_cdc"]["por_region"][region]["Volumen"], 
            stats["r1_cdc"]["por_region"][region]["Obras"]
        ])
        time.sleep(0.2)
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado con la lógica exacta del Excel!")

if __name__ == "__main__":
    generar_indicadores()
