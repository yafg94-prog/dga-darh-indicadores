import json
import pandas as pd
import time
from datetime import datetime

def extraer_anio(fecha_str):
    """Extrae el año manejando formatos DD-MM-YYYY o YYYY-MM-DD"""
    if pd.isna(fecha_str) or not fecha_str: return 0
    fecha_str = str(fecha_str).strip()
    if len(fecha_str) >= 4:
        try:
            # Si tiene formato 29-04-1997
            if '-' in fecha_str:
                return int(fecha_str.split('-')[-1])
            # Si tiene formato 1997-04-29
            elif '/' in fecha_str:
                return int(fecha_str.split('/')[-1])
            else:
                return int(fecha_str[:4])
        except:
            return 0
    return 0

def generar_indicadores():
    print("Iniciando lectura de la nueva planilla maestra...")
    try:
        # Leemos el Excel con los nuevos nombres de columnas
        df = pd.read_excel('datos_darh.xlsx')
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    print(f"Total de filas detectadas: {len(df)}")

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "r1_cdc": { "meta_anual": 9550, "resueltos_2026": 0, "total_consultados": 0, "pendientes": 0, "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, "por_region": {} },
        "r2_reconsideraciones": { "total": 0, "resueltos": 0, "pendientes": 0 },
        "r3_informes": 0, "r4_resoluciones": 0,
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        "r8_obras": { "VP": 0, "VC": 0 }, "r9_dp": 0, "r11_traslados": { "VT": 0, "VPC": 0 }
    }

    for i, row in df.iterrows():
        if i % 5000 == 0: print(f"Procesando {i} de {len(df)}...")
        
        codigo = str(row.get('Código de Expediente', '')).strip()
        if not codigo or codigo == 'nan': continue
            
        tipo = codigo.split('-')[0] if '-' in codigo else 'Desconocido'
        
        # Extraer región desde el código (Ej: ND-0101-2 -> Región 01 -> 1)
        region = 0
        partes_codigo = codigo.split('-')
        if len(partes_codigo) > 1:
            try: region = int(partes_codigo[1][:2])
            except ValueError: region = 0

        # Columnas de la nueva planilla
        estado = str(row.get('Estado', '')).strip().upper()
        peticionario = str(row.get('Nombre Solicitante', '')).lower()
        articulo_transitorio = str(row.get('Articulo Transitorio', '')).strip().upper()
        
        f_ing_dga = row.get('Fecha de Ingreso DGA')
        f_resolucion = row.get('Fecha Resolución / Envío Documento')
        
        anio_ingreso = extraer_anio(f_ing_dga)
        anio_resolucion = extraer_anio(f_resolucion)

        # =======================================================
        # LÓGICA DE CONTABILIZACIÓN (100% LOCAL)
        # =======================================================
        stats["r1_cdc"]["total_consultados"] += 1
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0}

        # Consideramos "Resuelto" si NO está pendiente
        es_resuelto = not estado.startswith('P') and estado != ""

        if es_resuelto:
            # 1. Meta 2026
            if anio_resolucion == 2026:
                stats["r1_cdc"]["resueltos_2026"] += 1

            # 2. Clasificación Regional (Minuta)
            if tipo in ["VP", "VC"]:
                stats["r1_cdc"]["c4_obras"] += 1
                stats["r1_cdc"]["por_region"][region]["Obras"] += 1
                
            elif any(x in peticionario for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval", "essal", "aguas del altiplano"]):
                stats["r1_cdc"]["c2_ssr"] += 1
                stats["r1_cdc"]["por_region"][region]["SSR"] += 1
                
            elif tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"]:
                # Si el año de ingreso es menor a 2024, es > 2 AÑOS. Si es 2024 o más, es VOLUMEN.
                if anio_ingreso > 1900 and anio_ingreso < 2024:
                    stats["r1_cdc"]["c1_t2anios"] += 1
                    stats["r1_cdc"]["por_region"][region]["t>2"] += 1
                elif anio_ingreso >= 2024:
                    stats["r1_cdc"]["c3_volumen"] += 1
                    stats["r1_cdc"]["por_region"][region]["Volumen"] += 1

            # 3. R6 (Gráficos históricos)
            anio_graf = str(anio_resolucion if anio_resolucion > 0 else anio_ingreso)
            stats["r6_resueltos"]["por_anio"][anio_graf] = stats["r6_resueltos"]["por_anio"].get(anio_graf, 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1

            # 4. Otros Reportes (R2, R3, R4, R8, R9, R11)
            stats["r4_resoluciones"] += 1
            
            if tipo in ["ND", "NR"]: stats["r3_informes"] += 1
            
            if tipo == "VP": stats["r8_obras"]["VP"] += 1
            if tipo == "VC": stats["r8_obras"]["VC"] += 1
            if tipo == "DP": stats["r9_dp"] += 1
            if tipo == "VT": stats["r11_traslados"]["VT"] += 1
            if tipo == "VPC": stats["r11_traslados"]["VPC"] += 1
            
            if tipo == "REC" or "reconsidera" in estado.lower(): stats["r2_reconsideraciones"]["resueltos"] += 1

        else:
            stats["r1_cdc"]["pendientes"] += 1
            if tipo == "REC" or "reconsidera" in estado.lower(): stats["r2_reconsideraciones"]["pendientes"] += 1

        # Total Reconsideraciones
        if tipo == "REC" or "reconsidera" in estado.lower():
            stats["r2_reconsideraciones"]["total"] += 1

        # Totales Regionales
        stats["r1_cdc"]["por_region"][region]["Total"] = sum([
            stats["r1_cdc"]["por_region"][region]["t>2"], stats["r1_cdc"]["por_region"][region]["SSR"], 
            stats["r1_cdc"]["por_region"][region]["Volumen"], stats["r1_cdc"]["por_region"][region]["Obras"]
        ])
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado con éxito! Revisa indicadores.json")

if __name__ == "__main__":
    generar_indicadores()
