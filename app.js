async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        // Actualizar datos
        document.getElementById('fecha').textContent = data.fecha_actualizacion || "Sin fecha";
        document.getElementById('total').textContent = data.total_consultados || 0;
        document.getElementById('resueltos').textContent = data.resueltos || 0;
        document.getElementById('pendientes').textContent = data.pendientes || 0;
        
        // Indicadores Minuta
        document.getElementById('c1').textContent = data.comp_1_mas_2_anios || 0;
        document.getElementById('c3').textContent = data.comp_3_volumen_2024_2026 || 0;
        document.getElementById('c4').textContent = data.comp_4_obras_VP_VC || 0;

        // Barra de progreso (Meta: 9550)
        let meta = 9550;
        let resueltos = data.resueltos || 0;
        let porcentaje = Math.min((resueltos / meta) * 100, 100).toFixed(1);
        
        let barra = document.getElementById('barra-meta');
        barra.style.width = porcentaje + '%';
        barra.textContent = porcentaje + '%';
        document.getElementById('resueltos-meta').textContent = resueltos;

        // Gráfico
        const ctx = document.getElementById('graficoEstados').getContext('2d');
        new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: ['Resueltos', 'Pendientes'],
                datasets: [{
                    data: [resueltos, data.pendientes || 0],
                    backgroundColor: ['#27ae60', '#f39c12']
                }]
            }
        });
    } catch (error) {
        console.error("Error cargando datos:", error);
        document.getElementById('fecha').textContent = "Esperando ejecución del robot...";
    }
}
cargarDatos();
