import requests
import json

def diagnostico():
    # Usamos un código que sabemos que existe y está aprobado
    codigo = "VPC-1303-528-1" 
    url = "https://consulta-expedientes.mop.gob.cl/api/v1/results/get_detalle_solicitud"
    
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Referer": "https://consulta-expedientes.mop.gob.cl/"
    }

    print(f"--- CONSULTANDO EL CÓDIGO: {codigo} ---")
    response = requests.get(url, params={"cod_expediente_solicitud": codigo}, headers=headers, timeout=10)
    
    print(f"CÓDIGO HTTP DE RESPUESTA: {response.status_code}")
    
    print("\n--- TEXTO REAL DEVUELTO POR EL SERVIDOR DEL MOP ---")
    # Esto imprimirá el JSON crudo en la consola
    print(response.text)
    print("--------------------------------------------------")

if __name__ == "__main__":
    diagnostico()
