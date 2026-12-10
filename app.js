async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        document.getElementById('fecha').textContent = data.fecha_actualizacion || "Sin fecha";
        
        let total = data.total_consultados || 0;
        let resueltos = data.resueltos || 0;
        let pendientes = data.pendientes || 0;
        let meta = 9550; // Del PDF

        document.getElementById('total').textContent = total;
        document.getElementById('resueltos').textContent = resueltos;
        document.getElementById('pendientes').textContent = pendientes;
        
        let avance = ((resueltos / meta) * 100).toFixed(2);
        document.getElementById('porcentaje').textContent = avance + '%';

        // Explicación de la fórmula
        document.getElementById('explicacion-calculo').innerHTML = 
            `Para esta consulta de <strong>${total}</strong> expedientes, se encontraron <strong>${resueltos}</strong> resueltos. <br>
            El cálculo del avance hacia la meta es: (<strong>${resueltos}</strong> / <strong>${meta}</strong>) * 100 = <strong>${avance}%</strong>.<br>
            <em>* Nota: Para cumplir el 100% del indicador, el programa exige 9.550 resoluciones a nivel nacional.</em>`;

        // Componentes
        if(data.componentes) {
            document.getElementById('c1').textContent = data.componentes.c1_t2anios || 0;
            document.getElementById('c2').textContent = data.componentes.c2_ssr || 0;
            document.getElementById('c3').textContent = data.componentes.c3_volumen || 0;
            document.getElementById('c4').textContent = data.componentes.c4_obras || 0;
        }

        // Tabla
        let tbody = document.getElementById('tbody-regiones');
        tbody.innerHTML = ''; 
        
        if (data.por_region) {
            let regionesOrdenadas = Object.keys(data.por_region).sort((a, b) => a - b);
            regionesOrdenadas.forEach(region => {
                let r = data.por_region[region];
                let fila = `<tr>
                    <td><strong>${region}</strong></td>
                    <td>${r["t>2"]}</td>
                    <td>${r["SSR"]}</td>
                    <td>${r["Volumen"]}</td>
                    <td>${r["Obras"]}</td>
                    <td style="background:#e8f4f8;"><strong>${r["Total"]}</strong></td>
                    <td>${r["Recep"]}</td>
                    <td>${r["4/6T"]}</td>
                </tr>`;
                tbody.innerHTML += fila;
            });
        }

    } catch (error) {
        console.error("Error:", error);
        document.getElementById('fecha').textContent = "Error. Revisa el JSON.";
    }
}
cargarDatos();
