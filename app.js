let chartR6Anio = null;
let chartR6Tipo = null;

let r6Registros = [];
let r6ModoAgregado = false;
let r6AgregadoPorAnio = {};
let r6AgregadoPorTipo = {};
let r6AgregadoPorRegion = {};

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

function claveCol(k) {
    return norm(k).replace(/[^A-Z0-9]/g, "");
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

// Devuelve APROBADO / DENEGADO / DESISTIDO / RESUELTO o null si NO está resuelto
function clasificarEstadoResuelto(txt) {
    const e = norm(txt);
    if (!e) return null;

    // Excluir explícitamente todo lo que no sea resuelto final
    if (
        /PENDIENTE|EN\s+TRAMITE|TRAMITACION|ASIGNAD|RECIBID|INGRESAD|EN\s+PROCESO|ABIERT|SIN\s+RESOL|EN\s+REVISION|OBSERVAD|SUBSAN|EN\s+ANALISIS|EN\s+ESTUDIO|POR\s+RESOLVER|EN\s+ESPERA|EN\s+COLA|PARALIZAD|SUSPENDID|NO\s+RESUELT|EN\s+CURSO/.test(e)
    ) {
        return null;
    }

    if (/APROBAD|ACOGID|FAVORABLE|OTORGAD|CONCEDID/.test(e)) return "APROBADO";
    if (/DENEGAD|RECHAZAD|DESFAVORABLE|INADMISIB|NEGAD|REBOLS/.test(e)) return "DENEGADO";
    if (/DESISTID|DESISTIMIENTO|ABANDON/.test(e)) return "DESISTIDO";

    if (/RESUELT|TERMINAD|FINALIZAD|CERRAD/.test(e)) return "RESUELTO";

    return null;
}

function extraerAnioDeValor(valor) {
    if (valor === null || valor === undefined || valor === "") return null;

    if (typeof valor === "number") {
        // Fecha serial de Excel (ej: 45000)
        if (valor > 20000 && valor < 60000 && window.XLSX && XLSX.SSF) {
            try {
                const d = XLSX.SSF.parse_date_code(valor);
                if (d && d.y) return d.y;
            } catch (e) {}
        }
        if (valor >= 1900 && valor <= 2100) return Math.floor(valor);
    }

    const txt = limpiar(valor);
    const m = txt.match(/(19|20)\d{2}/);
    if (m) return Number(m[0]);

    const d = new Date(txt);
    if (!isNaN(d.getFullYear()) && d.getFullYear() >= 1900 && d.getFullYear() <= 2100) {
        return d.getFullYear();
    }

    return null;
}

function extraerAnio(obj) {
    const fecha = obtenerProp(obj, [
        "fecha_resolucion", "fecha_resuelto", "fecha_termino",
        "fecha_dictamen", "fecha_resol", "fecha_fin", "fecha_cierre",
        "fecha_doc", "f_doc", "fecha", "fecha_ingreso", "f_ingreso"
    ]);
    const anioFecha = extraerAnioDeValor(fecha);
    if (anioFecha) return anioFecha;

    const anioDirecto = obtenerProp(obj, ["anio", "año", "year", "periodo", "ano"]);
    return extraerAnioDeValor(anioDirecto);
}

function extraerTipo(obj) {
    const txt = norm(obtenerProp(obj, [
        "tipo", "codigo", "cod", "tipo_expediente", "tipo_proceso",
        "num_proceso", "nro_proceso", "proceso", "materia",
        "asunto", "clasificacion", "subtipo"
    ]));

    const m = txt.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|VE|VD|DP|SSR)\b/);
    if (m) return m[1];

    return "OTROS";
}

function extraerRegion(obj) {
    const r = limpiar(obtenerProp(obj, [
        "region", "región", "nom_region", "nombre_region",
        "region_nombre", "cod_region", "zona", "reg",
        "region_ssd", "region_dga"
    ]));
    if (!r) return "SIN REGIÓN";
    if (/^\d+$/.test(r)) return `REGIÓN ${r}`;
    return r.toUpperCase();
}

function normalizarPorAnioAgregado(porAnio) {
    const res = {};
    if (!porAnio || typeof porAnio !== "object") return res;

    Object.entries(porAnio).forEach(([anio, val]) => {
        if (typeof val === "number") {
            res[anio] = { aprobados: 0, denegados: 0, desistidos: 0, total: val };
        } else if (val && typeof val === "object") {
            const ap = Number(val.aprobados ?? val.aprobado ?? 0) || 0;
            const de = Number(val.denegados ?? val.denegado ?? 0) || 0;
            const ds = Number(val.desistidos ?? val.desistido ?? 0) || 0;
            const tot = Number(val.total ?? (ap + de + ds)) || 0;
            res[anio] = { aprobados: ap, denegados: de, desistidos: ds, total: tot };
        }
    });
    return res;
}

// =========================================================
// LECTURA DIRECTA DE datos_darh.xlsx PARA R6
// =========================================================
async function cargarFilasExcelR6() {
    const rutas = [
        "datos_darh.xlsx",
        "./datos_darh.xlsx",
        "datos/datos_darh.xlsx",
        "../datos_darh.xlsx"
    ];

    for (const ruta of rutas) {
        try {
            const resp = await fetch(ruta, { cache: "no-store" });
            if (!resp.ok) continue;

            const buffer = await resp.arrayBuffer();
            const wb = XLSX.read(buffer, { type: "array" });
            const ws = wb.Sheets[wb.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });

            if (rows && rows.length > 0) {
                console.log(`R6: datos_darh.xlsx cargado desde ${ruta} (${rows.length} filas)`);
                return rows;
            }
        } catch (e) {
            console.warn("R6: no se pudo leer", ruta, e.message);
        }
    }

    return null;
}

function procesarFilasExcelR6(rows) {
    r6Registros = [];
    r6ModoAgregado = false;

    // Identificar columnas clave en la primera fila
    const sample = rows[0] || {};
    const headers = Object.keys(sample);

    const esColEstado = h =>
        /ESTADO|SITUACION|RESULTADO|DICTAMEN|DECISION|RESOLUCION.*TIPO|TIPO.*RESOLUCION|FALLO|TERMINO_ESTADO/.test(claveCol(h));

    const esColFechaRes = h =>
        /FECHA.*RESOL|FECHA.*TERMINO|FECHA.*DICTAMEN|FECHA.*CIERRE|FECHA.*FIN|FECHA_RESOL/.test(claveCol(h));

    const esColFechaGen = h => /FECHA/.test(claveCol(h));
    const esColAnio = h => /^(ANO|ANIO|YEAR|PERIODO|AÑO)$/.test(claveCol(h));
    const esColTipo = h =>
        /TIPO|CODIGO|COD|MATERIA|PROCESO|ASUNTO|CLASIFICACION|SUBTIPO/.test(claveCol(h));
    const esColRegion = h => /REGION|ZONA|PROVINCIA/.test(claveCol(h));

    const colsEstado = headers.filter(esColEstado);
    const colsFechaRes = headers.filter(esColFechaRes);
    const colsFechaGen = headers.filter(esColFechaGen);
    const colsAnio = headers.filter(esColAnio);
    const colsTipo = headers.filter(esColTipo);
    const colsRegion = headers.filter(esColRegion);

    for (const row of rows) {
        // Concatenar todos los campos de estado/resultado
        const estadoTxt = colsEstado.map(c => row[c]).join(" ");
        const clasif = clasificarEstadoResuelto(estadoTxt);

        if (!clasif) continue; // Pendiente / en trámite / sin estado resuelto -> fuera

        // Año
        let anio = null;
        for (const c of colsFechaRes) {
            anio = extraerAnioDeValor(row[c]);
            if (anio) break;
        }
        if (!anio) {
            for (const c of colsAnio) {
                anio = extraerAnioDeValor(row[c]);
                if (anio) break;
            }
        }
        if (!anio) {
            for (const c of colsFechaGen) {
                anio = extraerAnioDeValor(row[c]);
                if (anio) break;
            }
        }
        if (!anio) continue;

        // Tipo
        const tipoTxt = colsTipo.map(c => row[c]).join(" ");
        const mTipo = norm(tipoTxt).match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|VE|VD|DP|SSR)\b/);
        const tipo = mTipo ? mTipo[1] : "OTROS";

        // Región
        const regionTxt = colsRegion.map(c => row[c]).find(v => limpiar(v)) || "";
        let region = limpiar(regionTxt).toUpperCase();
        if (!region) region = "SIN REGIÓN";
        else if (/^\d+$/.test(region)) region = `REGIÓN ${region}`;

        // Normalizar clasificación: si es RESUELTO genérico, lo dejamos como APROBADO
        // solo si no hay más detalle; igual queda dentro de resueltos.
        const resultadoFinal = clasif === "RESUELTO" ? "APROBADO" : clasif;

        r6Registros.push({
            anio,
            tipo,
            region,
            resultado: resultadoFinal
        });
    }

    console.log(`R6: ${r6Registros.length} expedientes resueltos detectados en Excel.`);
}

// =========================================================
// INICIALIZAR R6 (Excel primero, JSON como respaldo)
// =========================================================
async function inicializarR6(data) {
    const r6 = data.r6_resueltos || {};
    r6Registros = [];
    r6ModoAgregado = false;
    r6AgregadoPorAnio = {};
    r6AgregadoPorTipo = {};
    r6AgregadoPorRegion = {};

    // 1. Intentar leer datos_darh.xlsx
    const filasExcel = await cargarFilasExcelR6();
    if (filasExcel && filasExcel.length > 0) {
        procesarFilasExcelR6(filasExcel);
    }

    // 2. Si no hay registros desde Excel, intentar desde indicadores.json
    if (r6Registros.length === 0) {
        let lista = [];
        if (Array.isArray(r6)) lista = r6;
        else if (Array.isArray(r6.registros)) lista = r6.registros;
        else if (Array.isArray(r6.detalle)) lista = r6.detalle;
        else if (Array.isArray(r6.expedientes)) lista = r6.expedientes;
        else if (Array.isArray(r6.datos)) lista = r6.datos;

        if (lista.length > 0) {
            for (const item of lista) {
                const estadoTxt = obtenerProp(item, [
                    "estado", "situacion", "estado_expediente",
                    "resultado", "estado_final", "estado_tramite"
                ]);
                const clasif = clasificarEstadoResuelto(estadoTxt);
                if (!clasif) continue;

                const anio = extraerAnio(item);
                if (!anio) continue;

                const resultadoFinal = clasif === "RESUELTO" ? "APROBADO" : clasif;

                r6Registros.push({
                    anio,
                    tipo: extraerTipo(item),
                    region: extraerRegion(item),
                    resultado: resultadoFinal
                });
            }
        }
    }

    // 3. Si sigue vacío, usar agregados del JSON
    if (r6Registros.length === 0) {
        r6ModoAgregado = true;
        r6AgregadoPorAnio = normalizarPorAnioAgregado(r6.por_anio || {});
        r6AgregadoPorTipo = r6.por_tipo || {};
        r6AgregadoPorRegion = r6.por_region || {};
    }

    // Poblar desplegable de regiones
    const regiones = new Set();

    if (!r6ModoAgregado) {
        r6Registros.forEach(r => {
            if (r.region && r.region !== "SIN REGIÓN") regiones.add(r.region);
        });
    } else if (r6AgregadoPorRegion && typeof r6AgregadoPorRegion === "object") {
        Object.keys(r6AgregadoPorRegion).forEach(r => regiones.add(String(r).toUpperCase()));
    }

    const sel = document.getElementById("r6_filtro_region");
    if (sel) {
        const valorPrevio = sel.value || "TODAS";
        sel.innerHTML =
            `<option value="TODAS">Todas las regiones</option>` +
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
        for (const item of r6Registros) {
            if (regionFiltro !== "TODAS" && item.region !== regionFiltro) continue;

            const { anio, tipo, resultado } = item;

            if (!porAnio[anio]) {
                porAnio[anio] = { aprobados: 0, denegados: 0, desistidos: 0, total: 0 };
            }

            porAnio[anio].total++;
            totalResueltos++;

            if (resultado === "APROBADO") {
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
        let fuenteAnio = r6AgregadoPorAnio;
        let fuenteTipo = r6AgregadoPorTipo;

        if (regionFiltro !== "TODAS" && r6AgregadoPorRegion && r6AgregadoPorRegion[regionFiltro]) {
            const regData = r6AgregadoPorRegion[regionFiltro];
            if (regData.por_anio) fuenteAnio = normalizarPorAnioAgregado(regData.por_anio);
            if (regData.por_tipo) fuenteTipo = regData.por_tipo;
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

    // Gráfico por año (barras apiladas: Aprobados / Denegados / Desistidos)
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
// CARGA GENERAL
// =========================================================
async function cargarDatos() {
    try {
        const response = await fetch("indicadores.json", { cache: "no-store" });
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
        if (elR3 && !window.__R3_SSD_CALCULADO__) {
            elR3.textContent = data.r3_informes || 0;
        }

        const elR4 = document.getElementById("r4_resoluciones");
        if (elR4) elR4.textContent = data.r4_resoluciones || 0;

        // --- R6 ---
        await inicializarR6(data);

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
