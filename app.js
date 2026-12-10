async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        // Actualizar los números en pantalla
        document.getElementById('fecha').textContent = data.fecha_actualizacion;
        document.getElementById('total').textContent = data.totales.expedientes_consultados;
        document.getElementById('resueltos').textContent = data.totales.resueltos;
        document.getElementById('pendientes').textContent = data.totales.pendientes;

        // Crear el gráfico circular
        const ctx = document.getElementById('graficoEstados').getContext('2d');
        new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: ['Resueltos', 'Pendientes'],
                datasets: [{
                    data: [data.totales.resueltos, data.totales.pendientes],
                    backgroundColor: ['#27ae60', '#f39c12'],
                    borderWidth: 0
                }]
            },
            options: {
                responsive: true,
                plugins: {
                    legend: { position: 'bottom' }
                }
            }
        });
    } catch (error) {
        console.error("Error cargando datos:", error);
        document.getElementById('fecha').textContent = "Error. Ejecuta el workflow primero.";
    }
}
cargarDatos();
