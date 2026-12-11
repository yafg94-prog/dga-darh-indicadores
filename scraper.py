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
            if data and 'detalle' in data and data['detalle']:
                detalle = data['detalle']
                return str(detalle.get('SituacionActual', '')).strip(), str(detalle.get('RdaFechRes') or '')
    except Exception:
        pass
    return None, None

def extraer_anio(fecha_str):
    if pd.isna(fecha_str) or not fecha_str: return 0
    fecha_str = str(fecha_str).strip()
    if len(fecha_str) >= 4:
        try: return int(fecha_str[:4]) # YYYY
        except:
            try: return int(fecha_str[-4:]) # DD-MM-YYYY
            except: return 0
    return 0

def generar_indicadores():
    print("Leyendo Excel...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        df.columns = df.columns.str.strip()
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    print(f"Total de filas encontradas: {len(df)}")
    print("=== COLUMNAS DETECTADAS ===")
    print(df.columns.tolist())
    print("===========================")

    # AUTO-DETECTAR COLUMNAS (Busca fragmentos de texto)
    col_codigo = next((c for c in df.columns if 'Codigo' in c), None)
    col_estado = next((c for c in df.columns if 'Sit' in c or 'Estado' in c), None)
    col_peticionario = next((c for c in df.columns if 'Petic' in c or 'Nombre' in c), None)
    col_resolucion = next((c for c in df.columns if 'Resol' in c or 'Fecha F' in c), None)
    
    # Para las fechas de ingreso, busca las que digan 'Fecha'
    cols_fechas = [c for c in df.columns if 'Fecha' in c]

    print(f"Columna Código: {col_codigo}")
    print(f"Columna Estado: {col_estado}")
    print(f"Columna Peticionario: {col_peticionario}")
    print(f"Columna Resolución: {col_resolucion}")
    print(f"Columnas de Fechas: {cols_fechas}")

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "r1_cdc": { "meta_anual": 9550, "resueltos_2026": 0, "total_consultados": 0, "pendientes": 0, "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, "por_region": {} },
        "r2_reconsideraciones": { "total": 0, "resueltos": 0, "pendientes": 0 },
        "r3_informes": 0, "r4_resoluciones": 0,
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        "r8_obras": { "VP": 0, "VC": 0 }, "r9_dp": 0, "r11_traslados": { "VT": 0, "VPC": 0 }
    }

    for i, row in df.iterrows():
        if i % 2000 == 0: print(f"Procesando {i} de {len(df)}...")
        
        codigo = str(row[col_codigo]).strip() if col_codigo and pd.notna(row[col_codigo]) else ""
        if not codigo or codigo == 'nan': continue
            
        tipo = codigo.split('-')[0] if '-' in codigo else 'Desconocido'
        
        region = 0
        partes = codigo.split('-')
        if len(partes) > 1:
            try: region = int(partes[1][:2])
            except ValueError: region = 0
            
        estado_excel = str(row[col_estado]).upper().strip() if col_estado and pd.notna(row[col_estado]) else ""
        peticionario = str(row[col_peticionario]).lower().strip() if col_peticionario and pd.notna(row[col_peticionario]) else ""
        
        # Extraer años (usando la última fecha de ingreso si existe)
        anio_ingreso = 0
        for cf in reversed(cols_fechas):
            if cf != col_resolucion and pd.notna(row[cf]):
                anio_ingreso = extraer_anio(row[cf])
                break
                
        fecha_res_excel = row[col_resolucion] if col_resolucion and pd.notna(row[col_resolucion]) else ""
        anio_res_excel = extraer_anio(fecha_res_excel)

        # Imprimir primeras 3 filas para depurar
        if i < 3:
            print(f"DEBUG Fila {i}: Codigo='{codigo}' | Estado='{estado_excel}' | AñoIngreso={anio_ingreso} | AñoRes={anio_res_excel} | Peticionario='{peticionario}'")

        estado_final = estado_excel
        anio_res_final = anio_res_excel

        if estado_excel.startswith('P'):
            estado_api, fecha_res_api = consultar_api(codigo)
            if estado_api:
                estado_final = estado_api.upper()
                anio_res_final = extraer_anio(fecha_res_api) if fecha_res_api else anio_ingreso
            time.sleep(0.3)

        if anio_res_final == 0 and not estado_final.startswith('P'):
            anio_res_final = anio_ingreso

        stats["r1_cdc"]["total_consultados"] += 1
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}

        es_resuelto = not estado_final.startswith('P') and estado_final != ""

        if es_resuelto:
            if anio_res_final == 2026:
                stats["r1_cdc"]["resueltos_2026"] += 1

            if tipo in ["VP", "VC"]:
                stats["r1_cdc"]["c4_obras"] += 1
                stats["r1_cdc"]["por_region"][region]["Obras"] += 1
            elif any(x in peticionario for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval", "essal"]):
                stats["r1_cdc"]["c2_ssr"] += 1
                stats["r1_cdc"]["por_region"][region]["SSR"] += 1
            elif tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"]:
                if anio_ingreso > 1900 and anio_ingreso < 2024:
                    stats["r1_cdc"]["c1_t2anios"] += 1
                    stats["r1_cdc"]["por_region"][region]["t>2"] += 1
                elif anio_ingreso >= 2024:
                    stats["r1_cdc"]["c3_volumen"] += 1
                    stats["r1_cdc"]["por_region"][region]["Volumen"] += 1

            anio_graf = str(anio_res_final)
            stats["r6_resueltos"]["por_anio"][anio_graf] = stats["r6_resueltos"]["por_anio"].get(anio_graf, 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1

            if tipo == "VP": stats["r8_obras"]["VP"] += 1
            if tipo == "VC": stats["r8_obras"]["VC"] += 1
            if tipo == "DP": stats["r9_dp"] += 1
            if tipo == "VT": stats["r11_traslados"]["VT"] += 1
            if tipo == "VPC": stats["r11_traslados"]["VPC"] += 1
            
            stats["r4_resoluciones"] += 1
            if tipo in ["ND", "NR"]: stats["r3_informes"] += 1
            if tipo == "REC" or "reconsidera" in estado_final.lower(): stats["r2_reconsideraciones"]["resueltos"] += 1
        else:
            stats["r1_cdc"]["pendientes"] += 1
            if tipo == "REC" or "reconsidera" in estado_final.lower(): stats["r2_reconsideraciones"]["pendientes"] += 1

        stats["r1_cdc"]["por_region"][region]["Total"] = sum([
            stats["r1_cdc"]["por_region"][region]["t>2"], stats["r1_cdc"]["por_region"][region]["SSR"], 
            stats["r1_cdc"]["por_region"][region]["Volumen"], stats["r1_cdc"]["por_region"][region]["Obras"]
        ])
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado!")

if __name__ == "__main__":
    generar_indicadores()
