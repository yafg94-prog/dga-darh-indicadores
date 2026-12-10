async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        document.getElementById('fecha').textContent = data.fecha_actualizacion || "Sin fecha";
        
        // --- R1 CDC Y GESTIÓN ---
        if (data.r1_cdc) {
            document.getElementById('r1_total').textContent = data.r1_cdc.total;
            document.getElementById('r1_resueltos').textContent = data.r1_cdc.resueltos;
            document.getElementById('r1_pendientes').textContent = data.r1_cdc.pendientes;
            document.getElementById('c1').textContent = data.r1_cdc.c1_t2anios;
            document.getElementById('c2').textContent = data.r1_cdc.c2_ssr;
            document.getElementById('c3').textContent = data.r1_cdc.c3_volumen;
            document.getElementById('c4').textContent = data.r1_cdc.c4_obras;

            let tbody = document.getElementById('tbody-regiones');
            tbody.innerHTML = '';
            if (data.r1_cdc.por_region) {
                Object.keys(data.r1_cdc.por_region).sort((a, b) => a - b).forEach(region => {
                    let r = data.r1_cdc.por_region[region];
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
        }

        // --- R2 RECONSIDERACIONES ---
        if (data.r2_reconsideraciones) {
            document.getElementById('r2_total').textContent = data.r2_reconsideraciones.total;
            document.getElementById('r2_resueltos').textContent = data.r2_reconsideraciones.resueltos;
        }

        // --- R3 Y R4 INFORMES/RESOLUCIONES ---
        document.getElementById('r3_informes').textContent = data.r3_informes || 0;
        document.getElementById('r4_resoluciones').textContent = data.r4_resoluciones || 0;

        // --- R6 GRÁFICOS ---
        if(data.r6_resueltos) {
            new Chart(document.getElementById('grafico_r6_anio').getContext('2d'), {
                type: 'bar',
                data: {
                    labels: Object.keys(data.r6_resueltos.por_anio).sort(),
                    datasets: [{ label: 'Resueltos', data: Object.keys(data.r6_resueltos.por_anio).sort().map(k => data.r6_resueltos.por_anio[k]), backgroundColor: '#9b59b6' }]
                },
                options: { plugins: { title: { display: true, text: 'Por Año de Ingreso' } } }
            });

            new Chart(document.getElementById('grafico_r6_tipo').getContext('2d'), {
                type: 'doughnut',
                data: {
                    labels: Object.keys(data.r6_resueltos.por_tipo),
                    datasets: [{ data: Object.values(data.r6_resueltos.por_tipo), backgroundColor: ['#1abc9c', '#2ecc71', '#3498db', '#9b59b6', '#34495e'] }]
                },
                options: { plugins: { title: { display: true, text: 'Por Tipo de Trámite' } } }
            });
        }

        // --- R8, R9, R11 ---
        if(data.r8_obras) {
            document.getElementById('r8_vp').textContent = data.r8_obras.VP || 0;
            document.getElementById('r8_vc').textContent = data.r8_obras.VC || 0;
        }
        document.getElementById('r9_dp').textContent = data.r9_dp || 0;
        if(data.r11_traslados) {
            document.getElementById('r11_vt').textContent = data.r11_traslados.VT || 0;
            document.getElementById('r11_vpc').textContent = data.r11_traslados.VPC || 0;
        }

    } catch (error) {
        console.error("Error cargando datos:", error);
        document.getElementById('fecha').textContent = "Error. Ejecuta el robot.";
    }
}
cargarDatos();
