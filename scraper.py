import requests
import json
import pandas as pd
import time
import os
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
                return {"estado": "No Encontrado", "anio": 0, "region": 0, "solicitante": ""}
            
            detalle = data['detalle']
            estado = str(detalle.get('SituacionActual', 'Desconocido')).strip()
            fecha_str = str(detalle.get('ExpFechReceDga') or detalle.get('ExpFechIniGobe') or '')
            
            solicitantes = detalle.get('listaSolicitantes', [])
            solicitante_nombre = str(solicitantes[0].get('NombreSolicitante', '')).lower() if solicitantes else ""
            
            anio = 0
            if fecha_str and len(fecha_str) >= 4:
                try: anio = int(fecha_str[:4])
                except: pass

            partes = codigo.split('-')
            tipo = partes[0] if len(partes) > 0 else 'Desconocido'
            region = int(partes[1][:2]) if len(partes) > 1 else 0

            return {"tipo": tipo, "estado": estado, "anio": anio, "region": region, "solicitante": solicitante_nombre}
    except Exception:
        return {"estado": "Error Conexion", "anio": 0, "region": 0, "solicitante": ""}

def generar_indicadores():
    print("Iniciando extracción...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "total_consultados": 0, "resueltos": 0, "pendientes": 0,
        "minuta_darh": { "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0 },
        "r1_cdc": { "ingresos_por_anio": {}, "egresos_por_anio": {} },
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        "r8_obras": { "VP": 0, "VC": 0 },
        "por_region": {}
    }
    
    estados_resueltos = ["aprobada", "aprobado", "denegada", "denegado", "desistida", "desistido", "rechaza recurso", "terminado", "totalmente tramitado"]

    for i, cod in enumerate(lista_codigos):
        if i % 50 == 0: print(f"Procesando {i} de {len(lista_codigos)}...")
        
        res = consultar_api(cod)
        if res["estado"] in ["Error Conexion", "Error HTTP"]: continue
            
        stats["total_consultados"] += 1
        tipo, region, anio, estado, solicitante = res["tipo"], res["region"], res["anio"], res["estado"], res["solicitante"]
        estado_lower = estado.lower()
        
        # R1 (CDC): Ingresos por año (Stock no se puede calcular sin base histórica, usamos total)
        if anio > 2000:
            stats["r1_cdc"]["ingresos_por_anio"][str(anio)] = stats["r1_cdc"]["ingresos_por_anio"].get(str(anio), 0) + 1

        if region not in stats["por_region"]:
            stats["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}
        
        if any(e in estado_lower for e in estados_resueltos):
            stats["resueltos"] += 1
            
            # R1 (CDC): Egresos por año
            if anio > 2000:
                stats["r1_cdc"]["egresos_por_anio"][str(anio)] = stats["r1_cdc"]["egresos_por_anio"].get(str(anio), 0) + 1

            # R6: Resueltos por año y tipo
            stats["r6_resueltos"]["por_anio"][str(anio)] = stats["r6_resueltos"]["por_anio"].get(str(anio), 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1
            
            # Minuta DARH
            if tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"] and anio > 2000 and anio < 2024:
                stats["minuta_darh"]["c1_t2anios"] += 1
                stats["por_region"][region]["t>2"] += 1
            if any(x in solicitante for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval"]):
                stats["minuta_darh"]["c2_ssr"] += 1
                stats["por_region"][region]["SSR"] += 1
            if tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"] and anio >= 2024:
                stats["minuta_darh"]["c3_volumen"] += 1
                stats["por_region"][region]["Volumen"] += 1
            if tipo in ["VP", "VC"]:
                stats["minuta_darh"]["c4_obras"] += 1
                stats["por_region"][region]["Obras"] += 1
                
            # R8: Obras VP/VC
            if tipo in ["VP", "VC"]:
                stats["r8_obras"][tipo] += 1
        else:
            stats["pendientes"] += 1
            
        stats["por_region"][region]["Total"] = stats["por_region"][region]["t>2"] + stats["por_region"][region]["SSR"] + stats["por_region"][region]["Volumen"] + stats["por_region"][region]["Obras"]
        time.sleep(0.2)
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado! Archivo indicadores.json actualizado.")

if __name__ == "__main__":
    generar_indicadores()
