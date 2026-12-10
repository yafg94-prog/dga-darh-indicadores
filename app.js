async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        // Actualizar textos
        document.getElementById('fecha').textContent = data.fecha_actualizacion;
        document.getElementById('total').textContent = data.totales.expedientes_consultados;
        document.getElementById('resueltos').textContent = data.totales.resueltos;
        document.getElementById('pendientes').textContent = data.totales.pendientes;

        // Gráfico 1: Dona (Resueltos vs Pendientes)
        const ctxDona = document.getElementById('graficoEstados').getContext('2d');
        new Chart(ctxDona, {
            type: 'doughnut',
            data: {
                labels: ['Resueltos', 'Pendientes'],
                datasets: [{
                    data: [data.totales.resueltos, data.totales.pendientes],
                    backgroundColor: ['#27ae60', '#f39c12'],
                    borderWidth: 0
                }]
            },
            options: { plugins: { legend: { position: 'bottom' } } }
        });

        // Gráfico 2: Barras (Por tipo de expediente)
        const ctxBarras = document.getElementById('graficoTipos').getContext('2d');
        new Chart(ctxBarras, {
            type: 'bar',
            data: {
                labels: Object.keys(data.por_tipo),
                datasets: [{
                    label: 'Cantidad por Tipo',
                    data: Object.values(data.por_tipo),
                    backgroundColor: '#2980b9'
                }]
            },
            options: { plugins: { legend: { display: false } } }
        });

    } catch (error) {
        console.error("Error:", error);
        document.getElementById('fecha').textContent = "Error. Falta generar el JSON.";
    }
}
cargarDatos();
