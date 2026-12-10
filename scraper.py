import json
import time

def generar_indicadores():
    print("Iniciando extracción de datos...")
    
    resultados = [
        {"codigo": "ND-0203-183", "estado": "Totalmente Tramitado", "tipo": "ND"},
        {"codigo": "ND-0203-184", "estado": "En Tramitación", "tipo": "ND"},
        {"codigo": "NR-0101-001", "estado": "Totalmente Tramitado", "tipo": "NR"},
    ]
    
    total = len(resultados)
    resueltos = sum(1 for r in resultados if r['estado'] == "Totalmente Tramitado")
    pendientes = total - resueltos
    
    resumen = {
        "fecha_actualizacion": time.strftime("%Y-%m-%d %H:%M:%S"),
        "totales": {
            "expedientes_consultados": total,
            "resueltos": resueltos,
            "pendientes": pendientes
        },
        "detalle": resultados
    }
    
    with open('indicadores.json', 'w', encoding='utf-8') as f:
        json.dump(resumen, f, ensure_ascii=False, indent=4)
    
    print("¡Datos guardados!")

if __name__ == "__main__":
    generar_indicadores()
