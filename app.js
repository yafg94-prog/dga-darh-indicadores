let chartR6Anio = null;
let chartR6Tipo = null;

let r6Registros = [];
let r6ModoAgregado = false;
let r6AgregadoPorAnio = {};
let r6AgregadoPorTipo = {};
let r6AgregadoPorRegion = {};
let r6PorEstadoGlobal = {};

// =========================================================
// UTILIDADES
// =========================================================
function limpiar(t) {
    return String(t ?? "").replace(/\s+/g, " ").trim();
}

function norm(t) {
    return limpiar(t)
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toUpperCase();
}

function obtenerProp(obj, posibles) {
    if (!obj || typeof obj !== "object") return "";
    const claves = Object.keys(obj);

    for (const p of posibles) {
        const pn = norm(p);
        for (const k of claves) {
            if (norm(k) === pn) return obj[k];
        }
    }
    for (const p of posibles) {
        const pn = norm(p);
        for (const k of claves) {
            if (norm(k).includes(pn)) return obj[k];
        }
    }
    return "";
}

// Devuelve APROBADO / DENEGADO / DESISTIDO / RESUELTO o null (no resuelto)
function clasificarEstadoResuelto(txt) {
    const e = norm(txt);
    if (!e) return null;

    // Excluir explícitamente pendientes / intermedios
    if (/PENDIENTE|EN\s+TRAMITE|TRAMITACION|ASIGNAD|RECIBID|INGRESAD|EN\s+PROCESO|ABIERT|SIN\s+RESOL|EN\s+REVISION|OBSERVAD|SUBSAN|EN\s+ANALISIS|EN\s+ESTUDIO|POR\s+RESOLVER|EN\s+ESPERA/.test(e)) {
        return null;
    }

    if (/APROBAD|ACOGID|FAVORABLE|OTORGAD|CONCEDID/.test(e)) return "APROBADO";
    if (/DENEGAD|RECHAZAD|DESFAVORABLE|INADMISIB|NEGAD/.test(e)) return "DENEGADO";
    if (/DESISTID|DESISTIMIENTO|ABANDON/.test(e)) return "DESISTIDO";

    // Resuelto genérico sin detalle de resultado
    if (/RESUELT|TERMINAD|FINALIZAD|CERRAD/.test(e)) return "RESUELTO";

    return null;
}

function extraerAnio(obj) {
    const fechaTxt = limpiar(obtenerProp(obj, [
        "fecha_resolucion", "fecha_resuelto", "fecha_termino",
        "fecha_dictamen", "fecha_resol", "fecha_fin", "fecha_cierre",
        "fecha", "fecha_doc", "f_doc", "fecha_ingreso", "f_ingreso"
    ]));

    if (fechaTxt) {
        const m = fechaTxt.match(/(19|20)\d{2}/);
        if (m) return Number(m[0]);
        const d = new Date(fechaTxt);
        if (!isNaN(d.getFullYear()) && d.getFullYear() > 1900) return d.getFullYear();
    }

    const anioDirecto = parseInt(obtenerProp(obj, ["anio", "año", "year", "periodo"]), 10);
    if (!isNaN(anioDirecto) && anioDirecto > 1900) return anioDirecto;
    return null;
}

function extraerTipo(obj) {
    const txt = norm(obtenerProp(obj, [
        "tipo", "codigo", "cod", "tipo_expediente", "tipo_proceso",
        "num_proceso", "nro_proceso", "proceso", "materia", "asunto", "clasificacion"
    ]));
    const m = txt.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|VE|VD|DP|SSR)\b/);
    if (m) return m[1];
    return "OTROS";
}

function extraerRegion(obj) {
    const r = limpiar(obtenerProp(obj, [
        "region", "región", "region_ssd", "nom_region", "nombre_region",
        "region_nombre", "cod_region", "zona", "reg"
    ]));
    return r || "SIN REGIÓN";
}

function normalizarPorAnioAgregado(porAnio) {
    const res = {};
    if (!porAnio || typeof porAnio !== "object") return res;

    Object.entries(porAnio).forEach(([anio, val]) => {
        if (typeof val === "number") {
            res[anio] = { aprobados: val, denegados: 0, desistidos: 0, otros: 0, total: val };
        } else if (val && typeof val === "object") {
            const ap = Number(val.aprobados ?? val.aprobado ?? val.APROBADO ?? 0) || 0;
            const de = Number(val.denegados ?? val.denegado ?? val.DENEGADO ?? 0) || 0;
            const ds = Number(val.desistidos ?? val.desistido ?? val.DESISTIDO ?? 0) || 0;
            const tot = Number(val.total ?? (ap + de + ds)) || 0;
            res[anio] = {
                aprobados: ap,
                denegados: de,
                desistidos: ds,
                otros: Math.max(0, tot - ap - de - ds),
                total: tot
            };
        }
    });
    return res;
}

// =========================================================
// INICIALIZAR R6
// =========================================================
function inicializarR6(data) {
    const r6 = data.r6_resueltos || {};
    r6Registros = [];
    r6ModoAgregado = false;
    r6AgregadoPorAnio = {};
    r6AgregadoPorTipo = {};
    r6AgregadoPorRegion = {};
    r6PorEstadoGlobal = {};

    let lista = [];
    if (Array.isArray(r6)) lista = r6;
    else if (Array.isArray(r6.registros)) lista = r6.registros;
    else if (Array.isArray(r6.detalle)) lista = r6.detalle;
    else if (Array.isArray(r6.expedientes)) lista = r6.expedientes;
    else if (Array.isArray(r6.datos)) lista = r6.datos;

    if (lista.length > 0) {
        r6Registros = lista;
    } else if (r6.por_region && typeof r6.por_region === "object") {
        Object.entries(r6.por_region).forEach(([reg, val]) => {
            if (Array.isArray(val)) {
                val.forEach(item => r6Registros.push({ ...item, _region_forzada: reg }));
            } else if (val && Array.isArray(val.registros)) {
                val.registros.forEach(item => r6Registros.push({ ...item, _region_forzada: reg }));
            }
        });
    }

    if (r6Registros.length === 0) {
        r6ModoAgregado = true;
        r6AgregadoPorAnio = normalizarPorAnioAgregado(r6.por_anio || {});
        r6AgregadoPorTipo = r6.por_tipo || {};
        r6AgregadoPorRegion = r6.por_region || {};
        r6PorEstadoGlobal = r6.por_estado || r6.estados || {};
    }

    // Poblar select de regiones
    const regiones = new Set();

    if (!r6ModoAgregado) {
        r6Registros.forEach(reg => {
            const r = extraerRegion(reg) || reg._region_forzada;
            if (r) regiones.add(r.toUpperCase());
        });
    } else if (r6AgregadoPorRegion && typeof r6AgregadoPorRegion === "object") {
        Object.keys(r6AgregadoPorRegion).forEach(r => regiones.add(String(r).toUpperCase()));
    }

    const sel = document.getElementById("r6_filtro_region");
    if (sel) {
        const valorPrevio = sel.value || "TODAS";
        sel.innerHTML = `<option value="TODAS">Todas las regiones</option>` +
            [...regiones].sort().map(r => `<option value="${r}">${r}</option>`).join("");
        sel.value = [...regiones].includes(valorPrevio) ? valorPrevio : "TODAS";
        sel.onchange = renderR6;
    }

    renderR6();
}

// =========================================================
// RENDER R6
// =========================================================
function renderR6() {
    const sel = document.getElementById("r6_filtro_region");
    const regionFiltro = sel ? sel.value : "TODAS";

    let porAnio = {};
    let porTipo = {};
    let totalResueltos = 0;
    let totalAprobados = 0;
    let totalDenegados = 0;
    let totalDesistidos = 0;

    if (!r6ModoAgregado) {
        // Modo registros
        for (const exp of r6Registros) {
            const region = (extraerRegion(exp) || exp._region_forzada || "SIN REGIÓN").toUpperCase();

            if (regionFiltro !== "TODAS" && region !== regionFiltro) continue;

            const estadoTxt = obtenerProp(exp, [
                "estado", "situacion", "estado_expediente", "resultado",
                "estado_final", "estado_tramite", "resultado_final"
            ]);

            const resultado = clasificarEstadoResuelto(estadoTxt);
            if (!resultado) continue; // No resuelto -> omitir

            const anio = extraerAnio(exp);
            if (!anio) continue;

            const tipo = extraerTipo(exp);

            if (!porAnio[anio]) {
                porAnio[anio] = { aprobados: 0, denegados: 0, desistidos: 0, total: 0 };
            }

            porAnio[anio].total++;
            totalResueltos++;

            if (resultado === "APROBADO" || resultado === "RESUELTO") {
                porAnio[anio].aprobados++;
                totalAprobados++;
            } else if (resultado === "DENEGADO") {
                porAnio[anio].denegados++;
                totalDenegados++;
            } else if (resultado === "DESISTIDO") {
                porAnio[anio].desistidos++;
                totalDesistidos++;
            }

            porTipo[tipo] = (porTipo[tipo] || 0) + 1;
        }
    } else {
        // Modo agregado (se asume que por_anio ya contiene solo resueltos)
        let fuenteAnio = r6AgregadoPorAnio;
        let fuenteTipo = r6AgregadoPorTipo;

        if (regionFiltro !== "TODAS" && r6AgregadoPorRegion && r6AgregadoPorRegion[regionFiltro]) {
            const regData = r6AgregadoPorRegion[regionFiltro];
            if (regData.por_anio) {
                fuenteAnio = normalizarPorAnioAgregado(regData.por_anio);
            }
            if (regData.por_tipo) {
                fuenteTipo = regData.por_tipo;
            }
        }

        Object.entries(fuenteAnio).forEach(([anio, v]) => {
            porAnio[anio] = {
                aprobados: v.aprobados,
                denegados: v.denegados,
                desistidos: v.desistidos,
                total: v.total
            };
            totalResueltos += v.total;
            totalAprobados += v.aprobados;
            totalDenegados += v.denegados;
            totalDesistidos += v.desistidos;
        });

        if (fuenteTipo) {
            Object.entries(fuenteTipo).forEach(([k, v]) => {
                porTipo[k] = Number(v) || 0;
            });
        }

        // Si no hay desglose por estado, intentar tomarlo de por_estado global
        if (totalAprobados === 0 && totalDenegados === 0 && totalDesistidos === 0 && r6PorEstadoGlobal) {
            Object.entries(r6PorEstadoGlobal).forEach(([est, val]) => {
                const num = Number(val) || 0;
                const cls = clasificarEstadoResuelto(est);
                if (cls === "APROBADO") totalAprobados += num;
                else if (cls === "DENEGADO") totalDenegados += num;
                else if (cls === "DESISTIDO") totalDesistidos += num;
            });
        }
    }

    // KPIs
    const elTotal = document.getElementById("r6_total_resueltos");
    const elAp = document.getElementById("r6_aprobados");
    const elDe = document.getElementById("r6_denegados");
    const elDs = document.getElementById("r6_desistidos");

    if (elTotal) elTotal.textContent = totalResueltos.toLocaleString("es-CL");
    if (elAp) elAp.textContent = totalAprobados.toLocaleString("es-CL");
    if (elDe) elDe.textContent = totalDenegados.toLocaleString("es-CL");
    if (elDs) elDs.textContent = totalDesistidos.toLocaleString("es-CL");

    const aniosOrdenados = Object.keys(porAnio).map(Number).sort((a, b) => a - b);

    // Tabla por año
    const tbodyAnios = document.getElementById("tbody_r6_anios");
    if (tbodyAnios) {
        tbodyAnios.innerHTML = aniosOrdenados.map(a => {
            const d = porAnio[a];
            return `
                <tr>
                    <td><strong>${a}</strong></td>
                    <td>${d.aprobados}</td>
                    <td>${d.denegados}</td>
                    <td>${d.desistidos}</td>
                    <td><strong>${d.total}</strong></td>
                </tr>
            `;
        }).join("") || `<tr><td colspan="5">Sin registros resueltos</td></tr>`;
    }

    // Gráfico por año
    const ctxAnio = document.getElementById("grafico_r6_anio");
    if (ctxAnio && window.Chart) {
        if (chartR6Anio) {
            try { chartR6Anio.destroy(); } catch (e) {}
        }

        chartR6Anio = new Chart(ctxAnio.getContext("2d"), {
            type: "bar",
            data: {
                labels: aniosOrdenados.map(String),
                datasets: [
                    {
                        label: "Aprobados",
                        data: aniosOrdenados.map(a => porAnio[a].aprobados),
                        backgroundColor: "#27ae60"
                    },
                    {
                        label: "Denegados",
                        data: aniosOrdenados.map(a => porAnio[a].denegados),
                        backgroundColor: "#e74c3c"
                    },
                    {
                        label: "Desistidos",
                        data: aniosOrdenados.map(a => porAnio[a].desistidos),
                        backgroundColor: "#f39c12"
                    }
                ]
            },
            options: {
                responsive: true,
                plugins: {
                    title: { display: true, text: "Resueltos por Año" },
                    legend: { position: "top" }
                },
                scales: {
                    x: { stacked: true },
                    y: { stacked: true, beginAtZero: true }
                }
            }
        });
    }

    // Gráfico por tipo
    const ctxTipo = document.getElementById("grafico_r6_tipo");
    const tiposOrdenados = Object.entries(porTipo).sort((a, b) => b[1] - a[1]);

    if (ctxTipo && window.Chart) {
        if (chartR6Tipo) {
            try { chartR6Tipo.destroy(); } catch (e) {}
        }

        chartR6Tipo = new Chart(ctxTipo.getContext("2d"), {
            type: "doughnut",
            data: {
                labels: tiposOrdenados.map(([t]) => t),
                datasets: [{
                    data: tiposOrdenados.map(([, v]) => v),
                    backgroundColor: [
                        "#1abc9c", "#2ecc71", "#3498db", "#9b59b6",
                        "#34495e", "#16a085", "#27ae60", "#e67e22",
                        "#e74c3c", "#f1c40f", "#7f8c8d"
                    ]
                }]
            },
            options: {
                responsive: true,
                plugins: {
                    title: { display: true, text: "Resueltos por Tipo" },
                    legend: { position: "top" }
                }
            }
        });
    }
}

// =========================================================
// CARGA GENERAL (MANTIENE TODAS LAS SECCIONES)
// =========================================================
async function cargarDatos() {
    try {
        const response = await fetch("indicadores.json");
        const data = await response.json();

        document.getElementById("fecha").textContent = data.fecha_actualizacion || "Sin fecha";

        const generarDesgloseHTML = (estados) => {
            if (!estados) return "Sin desglose";
            return "<strong>Desglose:</strong> " +
                Object.entries(estados).map(([k, v]) => `${k}: ${v}`).join(" | ");
        };

        // --- R1 CDC Y GESTIÓN ---
        if (data.r1_cdc) {
            let meta = data.r1_cdc.meta_anual || 9550;
            let resueltos = data.r1_cdc.resueltos_2026 || 0;
            let porcentaje = Math.min((resueltos / meta) * 100, 100).toFixed(2);

            let barra = document.getElementById("barra-meta");
            if (barra) {
                barra.style.width = porcentaje + "%";
                barra.textContent = porcentaje + "%";
            }
            document.getElementById("resueltos-meta").textContent = resueltos;

            document.getElementById("c1").textContent = data.r1_cdc.c1_t2anios || 0;
            document.getElementById("c2").textContent = data.r1_cdc.c2_ssr || 0;
            document.getElementById("c3").textContent = data.r1_cdc.c3_volumen || 0;
            document.getElementById("c4").textContent = data.r1_cdc.c4_obras || 0;

            let tbody = document.getElementById("tbody-regiones");
            if (tbody) {
                tbody.innerHTML = "";
                if (data.r1_cdc.por_region) {
                    Object.keys(data.r1_cdc.por_region).sort((a, b) => a - b).forEach(region => {
                        let r = data.r1_cdc.por_region[region];
                        let log = r.logrado || { "t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0 };
                        let mta = r.meta || { "t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0 };

                        let avanceRegion = mta.Total > 0
                            ? ((log.Total / mta.Total) * 100).toFixed(1) + "%"
                            : "N/A";
                        let colorAvance = mta.Total > 0 && log.Total >= mta.Total ? "#27ae60" : "#333";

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
            document.getElementById("r2_total").textContent = data.r2_reconsideraciones.total || 0;
            document.getElementById("r2_resueltos").textContent = data.r2_reconsideraciones.resueltos || 0;
            document.getElementById("r2_desglose").innerHTML = generarDesgloseHTML(data.r2_reconsideraciones.estados);
        }

        // --- R3 Y R4 ---
        const elR3 = document.getElementById("r3_informes");
        if (elR3) elR3.textContent = data.r3_informes || 0;

        const elR4 = document.getElementById("r4_resoluciones");
        if (elR4) elR4.textContent = data.r4_resoluciones || 0;

        // --- R6 ---
        inicializarR6(data);

        // --- R8 OBRAS (VP y VC) ---
        if (data.r8_obras) {
            let vp = data.r8_obras.VP || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            document.getElementById("r8_vp_total").textContent = vp.total;
            document.getElementById("r8_vp_res").textContent = vp.resueltos;
            document.getElementById("r8_vp_pen").textContent = vp.pendientes;
            document.getElementById("r8_vp_estados").innerHTML = generarDesgloseHTML(vp.estados);

            let vc = data.r8_obras.VC || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            document.getElementById("r8_vc_total").textContent = vc.total;
            document.getElementById("r8_vc_res").textContent = vc.resueltos;
            document.getElementById("r8_vc_pen").textContent = vc.pendientes;
            document.getElementById("r8_vc_estados").innerHTML = generarDesgloseHTML(vc.estados);
        }

        // --- R9 DP ---
        if (data.r9_dp) {
            document.getElementById("r9_total").textContent = data.r9_dp.total;
            document.getElementById("r9_res").textContent = data.r9_dp.resueltos;
            document.getElementById("r9_pen").textContent = data.r9_dp.pendientes;
            document.getElementById("r9_estados").innerHTML = generarDesgloseHTML(data.r9_dp.estados);
        }

        // --- R11 TRASLADOS (VT y VPC) ---
        if (data.r11_traslados) {
            let vt = data.r11_traslados.VT || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            document.getElementById("r11_vt_total").textContent = vt.total;
            document.getElementById("r11_vt_res").textContent = vt.resueltos;
            document.getElementById("r11_vt_pen").textContent = vt.pendientes;
            document.getElementById("r11_vt_estados").innerHTML = generarDesgloseHTML(vt.estados);

            let vpc = data.r11_traslados.VPC || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            document.getElementById("r11_vpc_total").textContent = vpc.total;
            document.getElementById("r11_vpc_res").textContent = vpc.resueltos;
            document.getElementById("r11_vpc_pen").textContent = vpc.pendientes;
            document.getElementById("r11_vpc_estados").innerHTML = generarDesgloseHTML(vpc.estados);
        }

    } catch (error) {
        console.error("Error:", error);
        const elFecha = document.getElementById("fecha");
        if (elFecha) elFecha.textContent = "Error al cargar los datos.";
    }
}

cargarDatos();
