import requests
import json
import pandas as pd
import time
from datetime import datetime

URL_API = "https://consulta-expedientes.mop.gob.cl/api/v1/results/get_detalle_solicitud"

# DISFRAZ DE NAVEGADOR REAL (Con Session para mantener cookies)
session = requests.Session()
session.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "es-CL,es;q=0.9,en;q=0.8",
    "Referer": "https://consulta-expedientes.mop.gob.cl/",
    "Connection": "keep-alive"
})

def extraer_anio(fecha_str):
    if not fecha_str: return 0
    fecha_str = str(fecha_str)
    if len(fecha_str) >= 4:
        try: return int(fecha_str[:4])
        except:
            try: return int(fecha_str[-4:])
            except: return 0
    return 0

def consultar_api(codigo):
    # Intentamos hasta 3 veces por si el servidor se cae
    for intento in range(3):
        try:
            # Aumentamos el timeout a 30 segundos
            response = session.get(URL_API, params={"cod_expediente_solicitud": codigo}, timeout=30)
            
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
                
                anio_ingreso = extraer_anio(fecha_ingreso_str)
                anio_resolucion = extraer_anio(fecha_resolucion_str)

                partes = codigo.split('-')
                tipo = partes[0] if len(partes) > 0 else 'Desconocido'
                region = int(partes[1][:2]) if len(partes) > 1 else 0

                return {
                    "tipo": tipo, "estado": estado, "anio_ingreso": anio_ingreso, 
                    "anio_resolucion": anio_resolucion, "region": region, "solicitante": solicitante_nombre
                }
            elif response.status_code == 403:
                print(f"Bloqueo 403 en {codigo}. Esperando 5 seg...")
                time.sleep(5)
            else:
                return None
                
        except requests.exceptions.Timeout:
            if intento < 2:
                print(f"Timeout en {codigo}. Reintentando en 3 seg...")
                time.sleep(3)
            else:
                print(f"Fallo definitivo (Timeout) en {codigo}")
                return None
        except Exception as e:
            print(f"Error inesperado con {codigo}: {e}")
            return None
            
    return None

def generar_indicadores():
    print("Iniciando extracción...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        lista_codigos = df['CodigoCompleto'].dropna().astype(str).str.strip().tolist()
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    print(f"Se encontraron {len(lista_codigos)} expedientes.")

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "r1_cdc": { "meta_anual": 9550, "resueltos_2026": 0, "total_consultados": 0, "pendientes": 0, "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, "por_region": {} },
        "r2_reconsideraciones": { "total": 0, "resueltos": 0, "pendientes": 0 },
        "r3_informes": 0, "r4_resoluciones": 0,
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        "r8_obras": { "VP": 0, "VC": 0 }, "r9_dp": 0, "r11_traslados": { "VT": 0, "VPC": 0 }
    }
    
    estados_resueltos = ["aprobada", "aprobado", "denegada", "denegado", "desistida", "desistido", "rechaza recurso", "terminado", "totalmente tramitado"]

    for i, cod in enumerate(lista_codigos):
        if i % 10 == 0: print(f"Procesando {i} de {len(lista_codigos)}...")
        
        res = consultar_api(cod)
        if not res: continue
            
        tipo, region = res["tipo"], res["region"]
        anio_in, anio_res = res["anio_ingreso"], res["anio_resolucion"]
        estado_lower = res["estado"].lower()
        es_resuelto = any(e in estado_lower for e in estados_resueltos)

        stats["r1_cdc"]["total_consultados"] += 1
        
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}
        
        if es_resuelto:
            if anio_res == 2026 or (anio_res == 0 and anio_in == 2026):
                stats["r1_cdc"]["resueltos_2026"] += 1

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

            if tipo == "REC" or "reconsidera" in estado_lower or "rechaza recurso" in estado_lower:
                stats["r2_reconsideraciones"]["resueltos"] += 1
                
            stats["r4_resoluciones"] += 1
            if tipo in ["ND", "NR"]: stats["r3_informes"] += 1
            
            anio_grafico = str(anio_res if anio_res > 0 else anio_in)
            stats["r6_resueltos"]["por_anio"][anio_grafico] = stats["r6_resueltos"]["por_anio"].get(anio_grafico, 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1
            
            if tipo == "VP": stats["r8_obras"]["VP"] += 1
            if tipo == "VC": stats["r8_obras"]["VC"] += 1
            if tipo == "DP": stats["r9_dp"] += 1
            if tipo == "VT": stats["r11_traslados"]["VT"] += 1
            if tipo == "VPC": stats["r11_traslados"]["VPC"] += 1
        else:
            stats["r1_cdc"]["pendientes"] += 1
            if tipo == "REC" or "reconsidera" in estado_lower: stats["r2_reconsideraciones"]["pendientes"] += 1

        if tipo == "REC" or "reconsidera" in estado_lower or "rechaza recurso" in estado_lower:
            stats["r2_reconsideraciones"]["total"] += 1

        stats["r1_cdc"]["por_region"][region]["Total"] = sum([
            stats["r1_cdc"]["por_region"][region]["t>2"], stats["r1_cdc"]["por_region"][region]["SSR"], 
            stats["r1_cdc"]["por_region"][region]["Volumen"], stats["r1_cdc"]["por_region"][region]["Obras"]
        ])
        
        # Pausa un poco más larga para no despertar sospechas en el MOP
        time.sleep(0.5) 
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado!")

if __name__ == "__main__":
    generar_indicadores()
