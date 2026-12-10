async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        // Fecha de actualización
        document.getElementById('fecha').textContent = data.fecha_actualizacion || "Sin fecha";
        
        // ==========================================
        // 1. LÓGICA DE LA META COLECTIVA (MINUTA)
        // ==========================================
        let totalConsultados = data.total_consultados || 0;
        let resueltos = data.resueltos || 0;
        let meta = 9550; 
        let avance = ((resueltos / meta) * 100).toFixed(2);

        document.getElementById('explicacion-calculo').innerHTML = 
            `Para esta muestra de <strong>${totalConsultados}</strong> expedientes, se encontraron <strong>${resueltos}</strong> resueltos. <br>
            El cálculo del avance hacia la meta global es: (<strong>${resueltos}</strong> / <strong>${meta}</strong>) * 100 = <strong>${avance}%</strong>.`;

        if(data.minuta_darh) {
            document.getElementById('c1').textContent = data.minuta_darh.c1_t2anios || 0;
            document.getElementById('c2').textContent = data.minuta_darh.c2_ssr || 0;
            document.getElementById('c3').textContent = data.minuta_darh.c3_volumen || 0;
            document.getElementById('c4').textContent = data.minuta_darh.c4_obras || 0;
        }

        // Tabla Regional
        let tbody = document.getElementById('tbody-regiones');
        tbody.innerHTML = ''; 
        if (data.por_region) {
            let regionesOrdenadas = Object.keys(data.por_region).sort((a, b) => a - b);
            regionesOrdenadas.forEach(region => {
                let r = data.por_region[region];
                tbody.innerHTML += `<tr>
                    <td><strong>${region}</strong></td>
                    <td>${r["t>2"]}</td>
                    <td>${r["SSR"]}</td>
                    <td>${r["Volumen"]}</td>
                    <td>${r["Obras"]}</td>
                    <td style="background:#e8f4f8;"><strong>${r["Total"]}</strong></td>
                </tr>`;
            });
        }

        // ==========================================
        // 2. LÓGICA DEL REPORTE R1 (CDC)
        // ==========================================
        document.getElementById('r1_total').textContent = totalConsultados;
        document.getElementById('r1_resueltos').textContent = resueltos;
        document.getElementById('r1_pendientes').textContent = data.pendientes || 0;

        // ==========================================
        // 3. LÓGICA DEL REPORTE R6 (Gráficos)
        // ==========================================
        if(data.r6_resueltos) {
            const ctxAnio = document.getElementById('grafico_r6_anio').getContext('2d');
            new Chart(ctxAnio, {
                type: 'bar',
                data: {
                    labels: Object.keys(data.r6_resueltos.por_anio).sort(),
                    datasets: [{
                        label: 'Expedientes Resueltos',
                        data: Object.keys(data.r6_resueltos.por_anio).sort().map(k => data.r6_resueltos.por_anio[k]),
                        backgroundColor: '#3498db',
                        borderRadius: 4
                    }]
                },
                options: { plugins: { title: { display: true, text: 'Evolución Anual de Resoluciones' } } }
            });

            const ctxTipo = document.getElementById('grafico_r6_tipo').getContext('2d');
            new Chart(ctxTipo, {
                type: 'doughnut',
                data: {
                    labels: Object.keys(data.r6_resueltos.por_tipo),
                    datasets: [{
                        data: Object.values(data.r6_resueltos.por_tipo),
                        backgroundColor: ['#1abc9c', '#2ecc71', '#3498db', '#9b59b6', '#34495e', '#f1c40f']
                    }]
                },
                options: { plugins: { title: { display: true, text: 'Distribución por Tipo de Trámite' } } }
            });
        }

        // ==========================================
        // 4. LÓGICA DEL REPORTE R8 (Obras)
        // ==========================================
        if(data.r8_obras) {
            document.getElementById('r8_vp').textContent = data.r8_obras.VP || 0;
            document.getElementById('r8_vc').textContent = data.r8_obras.VC || 0;
        }

    } catch (error) {
        console.error("Error cargando datos:", error);
        document.getElementById('fecha').textContent = "Error. Ejecuta el robot (Actions).";
        document.getElementById('explicacion-calculo').textContent = "Faltan datos. Ejecuta el scraper.";
    }
}
cargarDatos();
