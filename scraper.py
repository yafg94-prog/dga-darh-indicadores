import json
import pandas as pd
import time
from datetime import datetime

def extraer_anio(fecha_str):
    if pd.isna(fecha_str) or not fecha_str: return 0
    fecha_str = str(fecha_str).strip()
    if len(fecha_str) >= 4:
        try:
            if '-' in fecha_str: return int(fecha_str.split('-')[-1])
            elif '/' in fecha_str: return int(fecha_str.split('/')[-1])
            else: return int(fecha_str[:4])
        except: return 0
    return 0

def generar_indicadores():
    print("Iniciando lectura y desglose por estado...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    print(f"Total de filas: {len(df)}")

    # Estructura base mejorada con "detalle" para cada R
    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "r1_cdc": { "meta_anual": 9550, "resueltos_2026": 0, "total_consultados": 0, "pendientes": 0, "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, "por_region": {} },
        "r2_reconsideraciones": { "total": 0, "resueltos": 0, "pendientes": 0, "estados": {} },
        "r3_informes": 0, "r4_resoluciones": 0,
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        
        # Nuevos objetos detallados para R8, R9, R11
        "r8_obras": { 
            "VP": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}}, 
            "VC": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}} 
        },
        "r9_dp": { "total": 0, "resueltos": 0, "pendientes": 0, "estados": {} },
        "r11_traslados": { 
            "VT": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}}, 
            "VPC": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}} 
        }
    }

    def actualizar_detalle(diccionario, estado_original, es_resuelto):
        diccionario["total"] += 1
        # Normalizar el estado para el desglose
        estado_limpio = estado_original.strip().capitalize() if estado_original else "Desconocido"
        
        if es_resuelto:
            diccionario["resueltos"] += 1
        else:
            diccionario["pendientes"] += 1
            
        # Guardar el desglose (Aprobada, Denegada, Pendiente DARH, etc.)
        if estado_limpio not in diccionario["estados"]:
            diccionario["estados"][estado_limpio] = 0
        diccionario["estados"][estado_limpio] += 1

    for i, row in df.iterrows():
        if i % 5000 == 0: print(f"Procesando {i} de {len(df)}...")
        
        codigo_raw = str(row.iloc[0]).strip()
        if not codigo_raw or codigo_raw == 'nan': continue
            
        partes_codigo = codigo_raw.upper().split('-')
        tipo = partes_codigo[0].strip() if len(partes_codigo) > 0 else 'DESCONOCIDO'
        
        region = 0
        if len(partes_codigo) > 1:
            try: region = int(partes_codigo[1][:2])
            except ValueError: region = 0

        col_estado = next((c for c in df.columns if 'Estado' in str(c)), None)
        col_pet = next((c for c in df.columns if 'Nombre' in str(c) or 'Solicitante' in str(c)), None)
        col_ing = next((c for c in df.columns if 'Ingreso DGA' in str(c)), None)
        col_res = next((c for c in df.columns if 'Resolución' in str(c) and 'Fecha' in str(c)), None)

        estado_raw = str(row[col_estado]).strip() if col_estado and pd.notna(row[col_estado]) else "Pendiente"
        estado = estado_raw.upper()
        peticionario = str(row[col_pet]).lower() if col_pet and pd.notna(row[col_pet]) else ""
        
        anio_ingreso = extraer_anio(row[col_ing]) if col_ing and pd.notna(row[col_ing]) else 0
        anio_resolucion = extraer_anio(row[col_res]) if col_res and pd.notna(row[col_res]) else 0

        es_resuelto = not estado.startswith('P') and estado != ""

        # --- R1 CDC ---
        stats["r1_cdc"]["total_consultados"] += 1
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}

        if es_resuelto:
            if anio_resolucion == 2026:
                stats["r1_cdc"]["resueltos_2026"] += 1

            if tipo in ["VP", "VC"]:
                stats["r1_cdc"]["c4_obras"] += 1
                stats["r1_cdc"]["por_region"][region]["Obras"] += 1
            elif any(x in peticionario for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval", "essal", "altiplano"]):
                stats["r1_cdc"]["c2_ssr"] += 1
                stats["r1_cdc"]["por_region"][region]["SSR"] += 1
            elif tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"]:
                if anio_ingreso > 1900 and anio_ingreso < 2024:
                    stats["r1_cdc"]["c1_t2anios"] += 1
                    stats["r1_cdc"]["por_region"][region]["t>2"] += 1
                elif anio_ingreso >= 2024:
                    stats["r1_cdc"]["c3_volumen"] += 1
                    stats["r1_cdc"]["por_region"][region]["Volumen"] += 1

            anio_graf = str(anio_resolucion if anio_resolucion > 0 else anio_ingreso)
            stats["r6_resueltos"]["por_anio"][anio_graf] = stats["r6_resueltos"]["por_anio"].get(anio_graf, 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1

            stats["r4_resoluciones"] += 1
            if tipo in ["ND", "NR"]: stats["r3_informes"] += 1

        else:
            stats["r1_cdc"]["pendientes"] += 1

        stats["r1_cdc"]["por_region"][region]["Total"] = sum([
            stats["r1_cdc"]["por_region"][region]["t>2"], stats["r1_cdc"]["por_region"][region]["SSR"], 
            stats["r1_cdc"]["por_region"][region]["Volumen"], stats["r1_cdc"]["por_region"][region]["Obras"]
        ])

        # --- R2 RECONSIDERACIONES ---
        if tipo == "REC" or "reconsidera" in estado.lower():
            actualizar_detalle(stats["r2_reconsideraciones"], estado_raw, es_resuelto)

        # --- R8 OBRAS (VP y VC) ---
        if tipo == "VP":
            actualizar_detalle(stats["r8_obras"]["VP"], estado_raw, es_resuelto)
        elif tipo == "VC":
            actualizar_detalle(stats["r8_obras"]["VC"], estado_raw, es_resuelto)

        # --- R9 DP ---
        if tipo == "DP":
            actualizar_detalle(stats["r9_dp"], estado_raw, es_resuelto)

        # --- R11 TRASLADOS (VT y VPC) ---
        if tipo == "VT":
            actualizar_detalle(stats["r11_traslados"]["VT"], estado_raw, es_resuelto)
        elif tipo == "VPC":
            actualizar_detalle(stats["r11_traslados"]["VPC"], estado_raw, es_resuelto)
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado con desglose de estados!")

if __name__ == "__main__":
    generar_indicadores()
