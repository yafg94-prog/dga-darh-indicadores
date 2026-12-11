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
    """Consulta la API solo para verificar si un 'P' cambió de estado"""
    try:
        response = requests.get(URL_API, params={"cod_expediente_solicitud": codigo}, headers=HEADERS, timeout=15)
        if response.status_code == 200:
            data = response.json()
            if data and 'detalle' in data and data['detalle']:
                detalle = data['detalle']
                estado = str(detalle.get('SituacionActual', '')).strip()
                fecha_res = str(detalle.get('RdaFechRes') or detalle.get('FechDocumento') or '')
                return estado, fecha_res
    except Exception:
        pass
    return None, None

def extraer_anio(fecha_str):
    if pd.isna(fecha_str) or not fecha_str: return 0
    fecha_str = str(fecha_str).strip()
    if len(fecha_str) >= 4:
        try: return int(fecha_str[:4]) # YYYY-MM-DD
        except:
            try: return int(fecha_str[-4:]) # DD-MM-YYYY
            except: return 0
    return 0

def generar_indicadores():
    print("Leyendo Excel y preparando datos...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
        df.columns = df.columns.str.strip() # Quitar espacios en los nombres de columnas
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    print(f"Total de filas encontradas: {len(df)}")
    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "r1_cdc": { "meta_anual": 9550, "resueltos_2026": 0, "total_consultados": 0, "pendientes": 0, "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, "por_region": {} },
        "r2_reconsideraciones": { "total": 0, "resueltos": 0, "pendientes": 0 },
        "r3_informes": 0, "r4_resoluciones": 0,
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        "r8_obras": { "VP": 0, "VC": 0 }, "r9_dp": 0, "r11_traslados": { "VT": 0, "VPC": 0 }
    }
    
    # Función auxiliar para buscar valores en columnas que pueden tener nombres variables
    def get_val(row, posibles):
        for p in posibles:
            for col in row.index:
                if p.lower() in col.lower() and pd.notna(row[col]):
                    return str(row[col]).strip()
        return ""

    for i, row in df.iterrows():
        if i % 1000 == 0: print(f"Procesando registro {i} de {len(df)}...")
        
        codigo = str(row.get('CodigoCompleto', '')).strip()
        if not codigo or codigo == 'nan': continue
            
        tipo = codigo.split('-')[0] if '-' in codigo else 'Desconocido'
        region = int(codigo.split('-')[1][:2]) if len(codigo.split('-')) > 1 else 0
        
        # Datos del Excel
        estado_excel = get_val(row, ['Sit. Actual', 'Situación Actual']).upper()
        peticionario = get_val(row, ['PETICIONARIO', 'Solicitante']).lower()
        
        # Las fechas en el Excel están en las columnas B y C (Fecha Ingreso y Fecha Ingreso.1)
        f_ing_orig = row.get('Fecha Ingreso')
        f_ing_final = row.get('Fecha Ingreso.1')
        anio_ingreso = extraer_anio(f_ing_final) if pd.notna(f_ing_final) else extraer_anio(f_ing_orig)

        fecha_res_excel = get_val(row, ['Fecha Resolución', 'Fecha Resolucion', 'Fecha F'])
        anio_res_excel = extraer_anio(fecha_res_excel)

        # =======================================================
        # LÓGICA HÍBRIDA
        # =======================================================
        estado_final = estado_excel
        anio_res_final = anio_res_excel

        # Si el Excel dice que está Pendiente (empieza con P), consultamos la API
        if estado_excel.startswith('P'):
            estado_api, fecha_res_api = consultar_api(codigo)
            if estado_api:
                estado_final = estado_api.upper()
                anio_res_final = extraer_anio(fecha_res_api) if fecha_res_api else anio_ingreso
            time.sleep(0.3) # Pausa solo para los pendientes

        # Si después de todo no tenemos año de resolución, pero está resuelto, asumimos el año de ingreso
        if anio_res_final == 0 and not estado_final.startswith('P'):
            anio_res_final = anio_ingreso

        # =======================================================
        # CONTABILIZACIÓN
        # =======================================================
        stats["r1_cdc"]["total_consultados"] += 1
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}

        # Validar si está resuelto (Aprobado, Denegado, Desistido, etc.)
        es_resuelto = not estado_final.startswith('P') and estado_final != ""

        if es_resuelto:
            # R1: Meta 2026
            if anio_res_final == 2026:
                stats["r1_cdc"]["resueltos_2026"] += 1

            # R1: Clasificación Regional (SSR, Obras, >2 años, Volumen)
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

            # R6: Gráficos históricos
            anio_graf = str(anio_res_final)
            stats["r6_resueltos"]["por_anio"][anio_graf] = stats["r6_resueltos"]["por_anio"].get(anio_graf, 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1

            # Otros Reportes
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
