async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        // Datos Generales
        document.getElementById('fecha').textContent = data.fecha_actualizacion || "Sin fecha";
        
        // R1 (CDC)
        document.getElementById('r1_total').textContent = data.total_consultados || 0;
        document.getElementById('r1_resueltos').textContent = data.resueltos || 0;
        document.getElementById('r1_pendientes').textContent = data.pendientes || 0;
        
        // Minuta DARH
        if(data.minuta_darh) {
            document.getElementById('c1').textContent = data.minuta_darh.c1_t2anios || 0;
            document.getElementById('c2').textContent = data.minuta_darh.c2_ssr || 0;
            document.getElementById('c3').textContent = data.minuta_darh.c3_volumen || 0;
            document.getElementById('c4').textContent = data.minuta_darh.c4_obras || 0;
        }

        // R8 (Obras)
        if(data.r8_obras) {
            document.getElementById('r8_vp').textContent = data.r8_obras.VP || 0;
            document.getElementById('r8_vc').textContent = data.r8_obras.VC || 0;
        }

        // R6 (Gráficos)
        if(data.r6_resueltos) {
            // Gráfico por Año
            const ctxAnio = document.getElementById('grafico_r6_anio').getContext('2d');
            new Chart(ctxAnio, {
                type: 'bar',
                data: {
                    labels: Object.keys(data.r6_resueltos.por_anio).sort(),
                    datasets: [{
                        label: 'Resueltos por Año',
                        data: Object.keys(data.r6_resueltos.por_anio).sort().map(k => data.r6_resueltos.por_anio[k]),
                        backgroundColor: '#3498db'
                    }]
                },
                options: { plugins: { title: { display: true, text: 'Evolución Anual' } } }
            });

            // Gráfico por Tipo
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
                options: { plugins: { title: { display: true, text: 'Distribución por Tipo' } } }
            });
        }

    } catch (error) {
        console.error("Error cargando datos:", error);
        document.getElementById('fecha').textContent = "Error. Ejecuta el robot.";
    }
}
cargarDatos();
