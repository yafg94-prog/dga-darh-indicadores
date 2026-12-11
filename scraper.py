import json
import pandas as pd
import time
from datetime import datetime

# METAS EXTRAÍDAS DE LA MINUTA DARH (Página 8)
METAS_REGION = {
    1: {"t>2": 7, "SSR": 0, "Volumen": 49, "Obras": 4, "Total": 60},
    2: {"t>2": 10, "SSR": 0, "Volumen": 110, "Obras": 30, "Total": 150},
    3: {"t>2": 50, "SSR": 1, "Volumen": 259, "Obras": 40, "Total": 350},
    4: {"t>2": 80, "SSR": 16, "Volumen": 224, "Obras": 50, "Total": 370},
    5: {"t>2": 600, "SSR": 20, "Volumen": 100, "Obras": 80, "Total": 800},
    6: {"t>2": 600, "SSR": 45, "Volumen": 105, "Obras": 100, "Total": 850},
    7: {"t>2": 700, "SSR": 35, "Volumen": 285, "Obras": 80, "Total": 1100},
    8: {"t>2": 376, "SSR": 25, "Volumen": 219, "Obras": 80, "Total": 700},
    9: {"t>2": 600, "SSR": 50, "Volumen": 290, "Obras": 60, "Total": 1000},
    10: {"t>2": 650, "SSR": 30, "Volumen": 420, "Obras": 100, "Total": 1200},
    11: {"t>2": 100, "SSR": 3, "Volumen": 277, "Obras": 20, "Total": 400},
    12: {"t>2": 2, "SSR": 0, "Volumen": 118, "Obras": 30, "Total": 150},
    13: {"t>2": 200, "SSR": 30, "Volumen": 370, "Obras": 200, "Total": 800},
    14: {"t>2": 250, "SSR": 15, "Volumen": 420, "Obras": 35, "Total": 720},
    15: {"t>2": 5, "SSR": 2, "Volumen": 141, "Obras": 2, "Total": 150},
    16: {"t>2": 370, "SSR": 23, "Volumen": 327, "Obras": 30, "Total": 750}
}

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
    print("Iniciando lectura con metas regionales y filtro 2026...")
    try:
        df = pd.read_excel('datos_darh.xlsx')
    except Exception as e:
        print(f"Error leyendo Excel: {e}")
        return

    stats = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "r1_cdc": { "meta_anual": 9550, "resueltos_2026": 0, "total_consultados": 0, "pendientes_stock": 0, "c1_t2anios": 0, "c2_ssr": 0, "c3_volumen": 0, "c4_obras": 0, "por_region": {} },
        "r2_reconsideraciones": { "total": 0, "resueltos": 0, "pendientes": 0, "estados": {} },
        "r3_informes": 0, "r4_resoluciones": 0,
        "r6_resueltos": { "por_anio": {}, "por_tipo": {} },
        "r8_obras": { "VP": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}}, "VC": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}} },
        "r9_dp": { "total": 0, "resueltos": 0, "pendientes": 0, "estados": {} },
        "r11_traslados": { "VT": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}}, "VPC": {"total": 0, "resueltos": 0, "pendientes": 0, "estados": {}} }
    }

    def actualizar_detalle(diccionario, estado_original, es_resuelto):
        diccionario["total"] += 1
        estado_limpio = estado_original.strip().capitalize() if estado_original else "Desconocido"
        if es_resuelto: diccionario["resueltos"] += 1
        else: diccionario["pendientes"] += 1
        if estado_limpio not in diccionario["estados"]: diccionario["estados"][estado_limpio] = 0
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

        # =======================================================
        # R1: LÓGICA DE METAS Y AVANCE
        # =======================================================
        stats["r1_cdc"]["total_consultados"] += 1
        
        if region not in stats["r1_cdc"]["por_region"]:
            stats["r1_cdc"]["por_region"][region] = {
                "logrado": {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0},
                "meta": METAS_REGION.get(region, {"t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0})
            }

        categoria = ""
        if tipo in ["VP", "VC"]: categoria = "Obras"
        elif any(x in peticionario for x in ["sanitaria", "ssr", "rural", "aguas andinas", "essbio", "esval", "essal", "altiplano"]): categoria = "SSR"
        elif tipo in ["ND", "NR", "VF", "VPC", "VT", "UA", "NE", "VUC"]:
            if anio_ingreso > 1900 and anio_ingreso < 2024: categoria = "t>2"
            elif anio_ingreso >= 2024: categoria = "Volumen"

        if es_resuelto:
            # SOLO SUMAMOS SI SE RESOLVIÓ EN 2026
            if anio_resolucion == 2026:
                stats["r1_cdc"]["resueltos_2026"] += 1
                
                if categoria == "Obras": stats["r1_cdc"]["c4_obras"] += 1
                elif categoria == "SSR": stats["r1_cdc"]["c2_ssr"] += 1
                elif categoria == "t>2": stats["r1_cdc"]["c1_t2anios"] += 1
                elif categoria == "Volumen": stats["r1_cdc"]["c3_volumen"] += 1
                
                # Sumar al logrado regional
                if categoria in ["t>2", "SSR", "Volumen", "Obras"]:
                    stats["r1_cdc"]["por_region"][region]["logrado"][categoria] += 1
                    stats["r1_cdc"]["por_region"][region]["logrado"]["Total"] += 1

            # R6 (Histórico de todos los años, para gráfico)
            anio_graf = str(anio_resolucion if anio_resolucion > 0 else anio_ingreso)
            stats["r6_resueltos"]["por_anio"][anio_graf] = stats["r6_resueltos"]["por_anio"].get(anio_graf, 0) + 1
            stats["r6_resueltos"]["por_tipo"][tipo] = stats["r6_resueltos"]["por_tipo"].get(tipo, 0) + 1

            # R3 y R4 (AHORA SOLO 2026)
            if anio_resolucion == 2026:
                stats["r4_resoluciones"] += 1
                if tipo in ["ND", "NR"]: stats["r3_informes"] += 1

        else:
            stats["r1_cdc"]["pendientes_stock"] += 1

        # =======================================================
        # OTROS REPORTES (TAMBIÉN FILTRADOS A 2026 SI ESTÁN RESUELTOS)
        # =======================================================
        if tipo == "REC" or "reconsidera" in estado.lower():
            actualizar_detalle(stats["r2_reconsideraciones"], estado_raw, es_resuelto and anio_resolucion == 2026)

        if tipo == "VP": actualizar_detalle(stats["r8_obras"]["VP"], estado_raw, es_resuelto and anio_resolucion == 2026)
        elif tipo == "VC": actualizar_detalle(stats["r8_obras"]["VC"], estado_raw, es_resuelto and anio_resolucion == 2026)
        
        if tipo == "DP": actualizar_detalle(stats["r9_dp"], estado_raw, es_resuelto and anio_resolucion == 2026)
        
        if tipo == "VT": actualizar_detalle(stats["r11_traslados"]["VT"], estado_raw, es_resuelto and anio_resolucion == 2026)
        elif tipo == "VPC": actualizar_detalle(stats["r11_traslados"]["VPC"], estado_raw, es_resuelto and anio_resolucion == 2026)
        
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=4)
    print("¡Proceso terminado! Con metas y filtro 2026 aplicado.")

if __name__ == "__main__":
    generar_indicadores()
