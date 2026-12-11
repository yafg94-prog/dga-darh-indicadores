async function cargarDatos() {
    try {
        const response = await fetch('indicadores.json');
        const data = await response.json();

        document.getElementById('fecha').textContent = data.fecha_actualizacion || "Sin fecha";
        
        const generarDesgloseHTML = (estados) => {
            if (!estados) return "Sin desglose";
            return "<strong>Desglose:</strong> " + Object.entries(estados).map(([k, v]) => `${k}: ${v}`).join(" | ");
        };

        // --- R1 CDC Y GESTIÓN ---
        if (data.r1_cdc) {
            let meta = data.r1_cdc.meta_anual || 9550;
            let resueltos = data.r1_cdc.resueltos_2026 || 0;
            let porcentaje = Math.min((resueltos / meta) * 100, 100).toFixed(2);
            
            let barra = document.getElementById('barra-meta');
            if (barra) {
                barra.style.width = porcentaje + '%';
                barra.textContent = porcentaje + '%';
            }
            document.getElementById('resueltos-meta').textContent = resueltos;

            document.getElementById('c1').textContent = data.r1_cdc.c1_t2anios || 0;
            document.getElementById('c2').textContent = data.r1_cdc.c2_ssr || 0;
            document.getElementById('c3').textContent = data.r1_cdc.c3_volumen || 0;
            document.getElementById('c4').textContent = data.r1_cdc.c4_obras || 0;

            let tbody = document.getElementById('tbody-regiones');
            if (tbody) {
                tbody.innerHTML = '';
                if (data.r1_cdc.por_region) {
                    Object.keys(data.r1_cdc.por_region).sort((a, b) => a - b).forEach(region => {
                        let r = data.r1_cdc.por_region[region];
                        let log = r.logrado || { "t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0 };
                        let mta = r.meta || { "t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0 };
                        
                        let avanceRegion = mta.Total > 0 ? ((log.Total / mta.Total) * 100).toFixed(1) + '%' : 'N/A';
                        let colorAvance = mta.Total > 0 && log.Total >= mta.Total ? '#27ae60' : '#333';

                        tbody.innerHTML += `<tr>
                            <td><strong>${region}</strong></td>
                            <td>${log["t>2"]} / ${mta["t>2"]}</td>
                            <td>${log["Obras"]} / ${mta["Obras"]}</td>
                            <td>${log["SSR"]} / ${mta["SSR"]}</td>
                            <td>${log["Volumen"]} / ${mta["Volumen"]}</td>
                            <td><strong>${log["Total"]} / ${mta["Total"]}</strong></td>
                            <td style="color:${colorAvance}; font-weight:bold;">${avanceRegion}</td>
                        </tr>`;
                    });
                }
            }
        }

        // --- R2 RECONSIDERACIONES ---
        if (data.r2_reconsideraciones) {
            document.getElementById('r2_total').textContent = data.r2_reconsideraciones.total || 0;
            document.getElementById('r2_resueltos').textContent = data.r2_reconsideraciones.resueltos || 0;
            document.getElementById('r2_desglose').innerHTML = generarDesgloseHTML(data.r2_reconsideraciones.estados);
        }

        // --- R3 Y R4 ---
        document.getElementById('r3_informes').textContent = data.r3_informes || 0;
        document.getElementById('r4_resoluciones').textContent = data.r4_resoluciones || 0;

        // --- R6 GRÁFICOS ---
        if (data.r6_resueltos && data.r6_resueltos.por_anio) {
            let canvasAnio = document.getElementById('grafico_r6_anio');
            if (canvasAnio) {
                new Chart(canvasAnio.getContext('2d'), {
                    type: 'bar',
                    data: {
                        labels: Object.keys(data.r6_resueltos.por_anio).sort(),
                        datasets: [{ label: 'Resueltos (Histórico)', data: Object.keys(data.r6_resueltos.por_anio).sort().map(k => data.r6_resueltos.por_anio[k]), backgroundColor: '#9b59b6' }]
                    },
                    options: { plugins: { title: { display: true, text: 'Por Año' } } }
                });
            }

            let canvasTipo = document.getElementById('grafico_r6_tipo');
            if (canvasTipo && data.r6_resueltos.por_tipo) {
                new Chart(canvasTipo.getContext('2d'), {
                    type: 'doughnut',
                    data: {
                        labels: Object.keys(data.r6_resueltos.por_tipo),
                        datasets: [{ data: Object.values(data.r6_resueltos.por_tipo), backgroundColor: ['#1abc9c', '#2ecc71', '#3498db', '#9b59b6', '#34495e'] }]
                    },
                    options: { plugins: { title: { display: true, text: 'Por Tipo' } } }
                });
            }
        }

        // --- R8 OBRAS (VP y VC) ---
        if (data.r8_obras) {
            let vp = data.r8_obras.VP || { total:0, resueltos:0, pendientes:0, estados:{} };
            document.getElementById('r8_vp_total').textContent = vp.total;
            document.getElementById('r8_vp_res').textContent = vp.resueltos;
            document.getElementById('r8_vp_pen').textContent = vp.pendientes;
            document.getElementById('r8_vp_estados').innerHTML = generarDesgloseHTML(vp.estados);
            
            let vc = data.r8_obras.VC || { total:0, resueltos:0, pendientes:0, estados:{} };
            document.getElementById('r8_vc_total').textContent = vc.total;
            document.getElementById('r8_vc_res').textContent = vc.resueltos;
            document.getElementById('r8_vc_pen').textContent = vc.pendientes;
            document.getElementById('r8_vc_estados').innerHTML = generarDesgloseHTML(vc.estados);
        }

        // --- R9 DP ---
        if (data.r9_dp) {
            document.getElementById('r9_total').textContent = data.r9_dp.total;
            document.getElementById('r9_res').textContent = data.r9_dp.resueltos;
            document.getElementById('r9_pen').textContent = data.r9_dp.pendientes;
            document.getElementById('r9_estados').innerHTML = generarDesgloseHTML(data.r9_dp.estados);
        }

        // --- R11 TRASLADOS (VT y VPC) ---
        if (data.r11_traslados) {
            let vt = data.r11_traslados.VT || { total:0, resueltos:0, pendientes:0, estados:{} };
            document.getElementById('r11_vt_total').textContent = vt.total;
            document.getElementById('r11_vt_res').textContent = vt.resueltos;
            document.getElementById('r11_vt_pen').textContent = vt.pendientes;
            document.getElementById('r11_vt_estados').innerHTML = generarDesgloseHTML(vt.estados);
            
            let vpc = data.r11_traslados.VPC || { total:0, resueltos:0, pendientes:0, estados:{} };
            document.getElementById('r11_vpc_total').textContent = vpc.total;
            document.getElementById('r11_vpc_res').textContent = vpc.resueltos;
            document.getElementById('r11_vpc_pen').textContent = vpc.pendientes;
            document.getElementById('r11_vpc_estados').innerHTML = generarDesgloseHTML(vpc.estados);
        }

    } catch (error) {
        console.error("Error:", error);
        document.getElementById('fecha').textContent = "Error al cargar los datos.";
    }
}
cargarDatos();
