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
            
            estado = str(detalle.get('SituacionActual', 'Desconocido')).strip()
            fecha_ingreso_str = str(detalle.get('ExpFechReceDga') or detalle.get('ExpFechIniGobe') or '')
            fecha_resolucion_str = str(detalle.get('RdaFechRes') or detalle.get('FechDocumento') or '')
            
            solicitantes = detalle.get('listaSolicitantes', [])
            solicitante_nombre = str(solicitantes[0].get('NombreSolicitante', '')).lower() if solicitantes else ""
            
            anio_ingreso = int(fecha_ingreso_str[:4]) if len(fecha_ingreso_str) >= 4 else 0
            anio_resolucion = int(fecha_resolucion_str[:4]) if len(fecha_resolucion_str) >= 4 else 0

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
    print("Iniciando extracción...")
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
        },
        "r2_reconsideraciones": { "total": 0, "resueltos": 0, "pendientes": 0 },
        "r3_informes": 0, 
        "r4_resoluciones": 0,
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        "r8_obras": { "VP": 0, "VC": 0 },
        "r9_dp": 0,
        "r11_traslados": { "VT": 0, "VPC": 0 }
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
        
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}
        
        # -----------------------------------------
        # LÓGICA DE RESUELTOS
        # -----------------------------------------
        if es_resuelto:
            # R1 CDC: Indicador principal (Resueltos en 2026)
            if anio_res == 2026:
                stats["r1_cdc"]["resueltos_2026"] += 1

            # Clasificación Meta (Para la tabla regional)
            if tipo in ["VP", "VC"]:
                stats["r1_cdc"]["c4_obras"] += 1
                stats["r1_cdc"]["por_region"][region]["Obras"] += 1
            elif any(x in res["solicitante"] for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval"]):
                stats["r1_cdc"]["c2_ssr"] += 1
                stats["r1_cdc"]["por_region"][region]["SSR"] += 1
            elif tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"]:
                if anio_in < 2024:
                    stats["r1_cdc"]["c1_t2anios"] += 1
                    stats["r1_cdc"]["por_region"][region]["t>2"] += 1
                else:
                    stats["r1_cdc"]["c3_volumen"] += 1
                    stats["r1_cdc"]["por_region"][region]["Volumen"] += 1

            # R2: Reconsideraciones
            if tipo == "REC" or "reconsidera" in estado_lower or "rechaza recurso" in estado_lower:
                stats["r2_reconsideraciones"]["resueltos"] += 1
                
            # R3 y R4: Informes y Resoluciones
            stats["r4_resoluciones"] += 1
            if tipo in ["ND", "NR"]:
                stats["r3_informes"] += 1
            
            # R6: Histórico resueltos
            stats["r6_resueltos"]["por_anio"][str(anio_res)] = stats["r6_resueltos"]["por_anio"].get(str(anio_res), 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1
            
            # R8: Obras VP/VC
            if tipo == "VP": stats["r8_obras"]["VP"] += 1
            if tipo == "VC": stats["r8_obras"]["VC"] += 1

            # R9: DP
            if tipo == "DP": stats["r9_dp"] += 1
            
            # R11: Traslados
            if tipo == "VT": stats["r11_traslados"]["VT"] += 1
            if tipo == "VPC": stats["r11_traslados"]["VPC"] += 1

        else:
            stats["r1_cdc"]["pendientes"] += 1
            if tipo == "REC" or "reconsidera" in estado_lower:
                stats["r2_reconsideraciones"]["pendientes"] += 1

        # R2: Total Reconsideraciones
        if tipo == "REC" or "reconsidera" in estado_lower or "rechaza recurso" in estado_lower:
            stats["r2_reconsideraciones"]["total"] += 1

        # Cierre Regional
        stats["r1_cdc"]["por_region"][region]["Total"] = sum([
            stats["r1_cdc"]["por_region"][region]["t>2"], 
            stats["r1_cdc"]["por_region"][region]["SSR"], 
            stats["r1_cdc"]["por_region"][region]["Volumen"], 
            stats["r1_cdc"]["por_region"][region]["Obras"]
        ])

        time.sleep(0.2)
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado con éxito!")

if __name__ == "__main__":
    generar_indicadores()
