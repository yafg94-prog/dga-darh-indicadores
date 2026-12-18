/* =========================================================
   Dashboard Sábana S2 (Data Lake DARH) - app.js completo
   ========================================================= */
(function () {
    "use strict";

    /* ---------- estado R6 ---------- */
    let chartR6Anio = null;
    let chartR6Tipo = null;

    let r6Records = [];
    let r6Mode = "none"; // "records" | "agg" | "none"
    let r6AggPorAnio = {};
    let r6AggPorTipo = {};
    let r6AggPorRegion = {};

    const RE_NO_RESUELTO = /PENDIENTE|EN\s+TRAMITE|TRAMITACION|ASIGNAD|RECIBID|INGRESAD|EN\s+PROCESO|ABIERT|SIN\s+RESOL|EN\s+REVISION|OBSERVAD|SUBSAN|EN\s+ANALISIS|EN\s+ESTUDIO|POR\s+RESOLVER|EN\s+ESPERA|EN\s+COLA|PARALIZAD|SUSPENDID|NO\s+RESUELT|EN\s+CURSO|EN\s+EVALUACION/;

    /* ---------- utilidades ---------- */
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

    function fmtNum(n) {
        return (Number(n) || 0).toLocaleString("es-CL");
    }

    function getEl(id) {
        return document.getElementById(id);
    }

    function setText(id, val) {
        const el = getEl(id);
        if (el) el.textContent = val;
    }

    function esVacio(v) {
        return v === null || v === undefined || limpiar(v) === "";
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

    /* ---------- clasificación de estados ---------- */
    function clasificarEstadoResuelto(txt) {
        const e = norm(txt);
        if (!e) return null;

        const esAprobado = /APROBAD|ACOGID|FAVORABLE|OTORGAD|CONCEDID|AUTORIZAD/.test(e);
        const esDenegado = /DENEGAD|RECHAZAD|DESFAVORABLE|INADMISIB|NEGAD|REBOLS/.test(e);
        const esDesistido = /DESISTID|DESISTIMIENTO|ABANDON/.test(e);
        const esResueltoGen = /RESUELT|TERMINAD|FINALIZAD|CERRAD|CONCLUID|DICTAD/.test(e);

        if (RE_NO_RESUELTO.test(e) && !esAprobado && !esDenegado && !esDesistido) {
            return null;
        }

        if (esAprobado) return "APROBADO";
        if (esDenegado) return "DENEGADO";
        if (esDesistido) return "DESISTIDO";
        if (esResueltoGen) return "RESUELTO";

        return null;
    }

    /* ---------- extracción de año ---------- */
    function extraerAnioDeValor(valor) {
        if (valor === null || valor === undefined || valor === "") return null;

        if (typeof valor === "number") {
            if (valor >= 1900 && valor <= 2100) return Math.floor(valor);
            if (valor > 20000 && valor < 60000 && window.XLSX && XLSX.SSF && XLSX.SSF.parse_date_code) {
                try {
                    const d = XLSX.SSF.parse_date_code(valor);
                    if (d && d.y) return d.y;
                } catch (e) {}
            }
        }

        if (valor instanceof Date && !isNaN(valor.getFullYear())) {
            return valor.getFullYear();
        }

        const txt = limpiar(valor);
        if (!txt) return null;

        const m = txt.match(/\b(19|20)\d{2}\b/);
        if (m) return Number(m[0]);

        const d = new Date(txt);
        if (!isNaN(d.getFullYear()) && d.getFullYear() >= 1900 && d.getFullYear() <= 2100) {
            return d.getFullYear();
        }
        return null;
    }

    /* ---------- lectura Excel ---------- */
    async function cargarFilasExcelR6() {
        if (!window.XLSX || !XLSX.read) {
            console.warn("[R6] SheetJS (XLSX) no está disponible en la página.");
            return null;
        }

        const rutas = [
            "datos_darh.xlsx",
            "./datos_darh.xlsx",
            "datos/datos_darh.xlsx",
            "docs/datos_darh.xlsx",
            "Datos_DARH.xlsx"
        ];

        for (const ruta of rutas) {
            try {
                const resp = await fetch(ruta, { cache: "no-store" });
                if (!resp.ok) continue;

                const buf = await resp.arrayBuffer();
                if (!buf || buf.byteLength < 100) continue;

                const wb = XLSX.read(buf, { type: "array" });
                if (!wb || !wb.SheetNames || !wb.SheetNames.length) continue;

                // Preferir hoja que tenga columna de estado/resultado
                for (const nombreHoja of wb.SheetNames) {
                    const ws = wb.Sheets[nombreHoja];
                    if (!ws) continue;

                    const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
                    if (!rows || !rows.length) continue;

                    const hstr = Object.keys(rows[0]).map(claveCol).join("|");
                    if (/ESTADO|RESULTADO|SITUACION|DICTAMEN|FALLO|DECISION|RESOLUCION/.test(hstr)) {
                        console.log('[R6] datos_darh.xlsx cargado (hoja "' + nombreHoja + '", ' + rows.length + " filas)");
                        return rows;
                    }
                }

                // Si ninguna hoja tiene columna de estado, usar la primera con datos
                const ws0 = wb.Sheets[wb.SheetNames[0]];
                const rows0 = XLSX.utils.sheet_to_json(ws0, { defval: "" });
                if (rows0 && rows0.length) {
                    console.log("[R6] Usando primera hoja de datos_darh.xlsx (" + rows0.length + " filas)");
                    return rows0;
                }
            } catch (e) {
                console.warn("[R6] No se pudo leer " + ruta + ": " + (e && e.message ? e.message : e));
            }
        }

        console.warn("[R6] No se encontró datos_darh.xlsx en el repositorio.");
        return null;
    }

    function procesarFilasExcelR6(rows) {
        r6Records = [];
        if (!rows || !rows.length) return;

        const headers = Object.keys(rows[0] || {});
        const findCols = (re) => headers.filter(h => re.test(claveCol(h)));

        const colsEstado = findCols(/ESTADO|RESULTADO|SITUACION|DICTAMEN|FALLO|DECISION/);
        const colsFechaRes = findCols(/FECHA.*(RESOL|RESUEL|TERMINO|DICTAMEN|CIERRE|FIN)/);
        const colsFecha = findCols(/FECHA/);
        const colsAnio = findCols(/^(ANO|ANIO|YEAR|PERIODO)$/);
        const colsTipo = findCols(/TIPO|CODIGO|COD|MATERIA|PROCESO|ASUNTO|CLASIFICACION|SUBTIPO|EXPEDIENTE/);
        const colsRegion = findCols(/REGION|ZONA|PROVINCIA|TERRITORIO/);

        for (const row of rows) {
            const estadoTxt = colsEstado.map(c => row[c]).join(" ");
            const resultado = clasificarEstadoResuelto(estadoTxt);
            if (!resultado) continue;

            let anio = null;
            for (const c of colsFechaRes) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            if (!anio) for (const c of colsAnio) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            if (!anio) for (const c of colsFecha) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            if (!anio) continue;

            const tipoTxt = norm(colsTipo.map(c => row[c]).join(" "));
            const mTipo = tipoTxt.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|VE|VD|DP|SSR)\b/);
            const tipo = mTipo ? mTipo[1] : "OTROS";

            let region = "";
            for (const c of colsRegion) {
                const v = limpiar(row[c]);
                if (v) { region = v.toUpperCase(); break; }
            }
            if (!region) region = "SIN REGIÓN";
            else if (/^\d+$/.test(region)) region = "REGIÓN " + region;

            r6Records.push({ anio: anio, tipo: tipo, region: region, resultado: resultado });
        }

        console.log("[R6] Expedientes resueltos detectados en Excel: " + r6Records.length);
    }

    /* ---------- fallback: agregados desde indicadores.json ---------- */
    function normalizarAnioVal(val) {
        const res = { aprobados: 0, denegados: 0, desistidos: 0, otros: 0, total: 0 };
        if (typeof val === "number") {
            res.total = val;
            return res;
        }
        if (!val || typeof val !== "object") return res;

        let hayEstados = false;
        let totalDecl = null;

        for (const [k, v] of Object.entries(val)) {
            const n = Number(v);
            if (isNaN(n)) continue;
            const kn = norm(k);

            if (/^TOTAL/.test(kn)) { totalDecl = n; continue; }
            if (RE_NO_RESUELTO.test(kn)) continue;

            const cls = clasificarEstadoResuelto(k);
            if (cls === "APROBADO" || /APROBAD/.test(kn)) { res.aprobados += n; hayEstados = true; }
            else if (cls === "DENEGADO" || /DENEG|RECHAZ/.test(kn)) { res.denegados += n; hayEstados = true; }
            else if (cls === "DESISTIDO" || /DESIST/.test(kn)) { res.desistidos += n; hayEstados = true; }
            else if (cls === "RESUELTO" || /RESUELT/.test(kn)) { res.otros += n; hayEstados = true; }
        }

        const suma = res.aprobados + res.denegados + res.desistidos + res.otros;
        res.total = hayEstados ? suma : (totalDecl !== null ? totalDecl : suma);
        return res;
    }

    function procesarR6Json(r6) {
        r6AggPorAnio = {};
        r6AggPorTipo = {};
        r6AggPorRegion = {};
        if (!r6 || typeof r6 !== "object") return;

        const porAnio = r6.por_anio || r6.porAnio || {};
        if (porAnio && typeof porAnio === "object") {
            for (const [anio, val] of Object.entries(porAnio)) {
                const n = normalizarAnioVal(val);
                if (n.total > 0) r6AggPorAnio[anio] = n;
            }
        }

        const porTipo = r6.por_tipo || r6.porTipo || {};
        if (porTipo && typeof porTipo === "object") {
            for (const [tipo, val] of Object.entries(porTipo)) {
                let n = 0;
                if (typeof val === "number") n = val;
                else if (val && typeof val === "object") {
                    const inner = normalizarAnioVal(val);
                    n = inner.total > 0 ? inner.total : (Number(val.total) || 0);
                }
                if (n > 0) r6AggPorTipo[tipo] = n;
            }
        }

        const porRegion = r6.por_region || r6.porRegion || {};
        if (porRegion && typeof porRegion === "object") {
            for (const [reg, val] of Object.entries(porRegion)) {
                const obj = { porAnio: {}, porTipo: {}, total: 0 };
                if (typeof val === "number") {
                    obj.total = val;
                } else if (val && typeof val === "object") {
                    const pa = val.por_anio || val.porAnio;
                    if (pa && typeof pa === "object") {
                        for (const [a, v] of Object.entries(pa)) {
                            const nn = normalizarAnioVal(v);
                            if (nn.total > 0) obj.porAnio[a] = nn;
                        }
                    }
                    const pt = val.por_tipo || val.porTipo;
                    if (pt && typeof pt === "object") {
                        for (const [t, v] of Object.entries(pt)) {
                            const n2 = typeof v === "number" ? v : (v && typeof v === "object" ? normalizarAnioVal(v).total : 0);
                            if (n2 > 0) obj.porTipo[t] = n2;
                        }
                    }
                    if (!Object.keys(obj.porAnio).length) {
                        const direct = normalizarAnioVal(val);
                        obj.total = direct.total;
                    } else {
                        obj.total = Object.values(obj.porAnio).reduce((s, x) => s + x.total, 0);
                    }
                }
                r6AggPorRegion[String(reg).toUpperCase()] = obj;
            }
        }
    }

    /* ---------- R6: inicialización ---------- */
    async function inicializarR6(data) {
        r6Records = [];
        r6Mode = "none";
        r6AggPorAnio = {};
        r6AggPorTipo = {};
        r6AggPorRegion = {};

        // 1) Excel
        let rows = null;
        try {
            rows = await cargarFilasExcelR6();
        } catch (e) {
            console.warn("[R6] Error cargando Excel:", e);
        }

        if (rows && rows.length) {
            try {
                procesarFilasExcelR6(rows);
            } catch (e) {
                console.error("[R6] Error procesando Excel:", e);
                r6Records = [];
            }
        }
        if (r6Records.length > 0) r6Mode = "records";

        // 2) Registros en JSON
        if (r6Mode === "none" && data && data.r6_resueltos) {
            const r6 = data.r6_resueltos;
            try {
                const lista =
                    Array.isArray(r6) ? r6 :
                    Array.isArray(r6.registros) ? r6.registros :
                    Array.isArray(r6.detalle) ? r6.detalle :
                    Array.isArray(r6.expedientes) ? r6.expedientes :
                    Array.isArray(r6.datos) ? r6.datos : [];

                for (const item of lista) {
                    const estadoTxt = obtenerProp(item, [
                        "estado", "situacion", "estado_expediente",
                        "resultado", "estado_final", "estado_tramite", "resultado_final"
                    ]);
                    const clasif = clasificarEstadoResuelto(estadoTxt);
                    if (!clasif) continue;

                    const fecha = obtenerProp(item, [
                        "fecha_resolucion", "fecha_resuelto", "fecha_termino",
                        "fecha_dictamen", "fecha", "fecha_doc", "f_doc"
                    ]);
                    const anio = extraerAnioDeValor(fecha) ||
                                 extraerAnioDeValor(obtenerProp(item, ["anio", "año", "year", "periodo"]));
                    if (!anio) continue;

                    const tipoTxt = norm(obtenerProp(item, [
                        "tipo", "codigo", "cod", "materia", "proceso", "asunto", "clasificacion"
                    ]));
                    const mTipo = tipoTxt.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|VE|VD|DP|SSR)\b/);

                    let region = limpiar(obtenerProp(item, [
                        "region", "region_ssd", "nom_region", "nombre_region", "zona"
                    ])).toUpperCase();
                    if (!region) region = "SIN REGIÓN";

                    r6Records.push({
                        anio: anio,
                        tipo: mTipo ? mTipo[1] : "OTROS",
                        region: region,
                        resultado: clasif
                    });
                }
            } catch (e) {
                console.warn("[R6] Error leyendo registros JSON:", e);
            }
            if (r6Records.length > 0) r6Mode = "records";
        }

        // 3) Agregados en JSON
        if (r6Mode === "none" && data && data.r6_resueltos) {
            try {
                procesarR6Json(data.r6_resueltos);
                if (Object.keys(r6AggPorAnio).length || Object.keys(r6AggPorTipo).length) {
                    r6Mode = "agg";
                    console.warn("[R6] Usando agregados de indicadores.json.");
                }
            } catch (e) {
                console.warn("[R6] Error procesando agregados JSON:", e);
            }
        }

        if (r6Mode === "none") {
            console.warn("[R6] No se encontraron datos de resueltos ni en Excel ni en JSON.");
        }

        poblarRegionesR6();
        renderR6();
    }

    function poblarRegionesR6() {
        const regiones = new Set();

        if (r6Mode === "records") {
            r6Records.forEach(r => {
                if (r.region && r.region !== "SIN REGIÓN") regiones.add(r.region);
            });
        } else if (r6Mode === "agg") {
            Object.keys(r6AggPorRegion).forEach(r => regiones.add(r));
        }

        const sel = getEl("r6_filtro_region");
        if (!sel) return;

        const prev = sel.value || "TODAS";
        let html = '<option value="TODAS">Todas las regiones</option>';
        [...regiones].sort().forEach(r => {
            html += '<option value="' + r + '">' + r + "</option>";
        });
        sel.innerHTML = html;
        sel.value = [...regiones].includes(prev) ? prev : "TODAS";
        sel.onchange = renderR6;
    }

    function renderR6() {
        const sel = getEl("r6_filtro_region");
        const filtroRegion = sel ? sel.value : "TODAS";

        let porAnio = {};
        let porTipo = {};
        let totalResueltos = 0;
        let totalAp = 0;
        let totalDe = 0;
        let totalDs = 0;
        let totalOtros = 0;

        if (r6Mode === "records") {
            for (const rec of r6Records) {
                if (filtroRegion !== "TODAS" && rec.region !== filtroRegion) continue;

                if (!porAnio[rec.anio]) {
                    porAnio[rec.anio] = { aprobados: 0, denegados: 0, desistidos: 0, otros: 0, total: 0 };
                }
                const y = porAnio[rec.anio];
                y.total++;
                totalResueltos++;

                if (rec.resultado === "APROBADO") { y.aprobados++; totalAp++; }
                else if (rec.resultado === "DENEGADO") { y.denegados++; totalDe++; }
                else if (rec.resultado === "DESISTIDO") { y.desistidos++; totalDs++; }
                else { y.otros++; totalOtros++; }

                porTipo[rec.tipo] = (porTipo[rec.tipo] || 0) + 1;
            }
        } else if (r6Mode === "agg") {
            let fuenteAnio = r6AggPorAnio;
            let fuenteTipo = r6AggPorTipo;

            if (filtroRegion !== "TODAS") {
                const reg = r6AggPorRegion[filtroRegion];
                if (reg) {
                    if (Object.keys(reg.porAnio).length) fuenteAnio = reg.porAnio;
                    if (Object.keys(reg.porTipo).length) fuenteTipo = reg.porTipo;
                } else {
                    fuenteAnio = {};
                    fuenteTipo = {};
                }
            }

            Object.entries(fuenteAnio).forEach(([anio, v]) => {
                porAnio[anio] = {
                    aprobados: v.aprobados,
                    denegados: v.denegados,
                    desistidos: v.desistidos,
                    otros: v.otros,
                    total: v.total
                };
                totalResueltos += v.total;
                totalAp += v.aprobados;
                totalDe += v.denegados;
                totalDs += v.desistidos;
                totalOtros += v.otros;
            });

            Object.entries(fuenteTipo).forEach(([t, n]) => {
                porTipo[t] = n;
            });
        }

        setText("r6_total_resueltos", fmtNum(totalResueltos));
        setText("r6_aprobados", fmtNum(totalAp));
        setText("r6_denegados", fmtNum(totalDe));
        setText("r6_desistidos", fmtNum(totalDs));

        const anios = Object.keys(porAnio)
            .map(n => Number(n))
            .filter(n => !isNaN(n))
            .sort((a, b) => a - b);

        const tbody = getEl("tbody_r6_anios");
        if (tbody) {
            if (!anios.length) {
                tbody.innerHTML = '<tr><td colspan="5">Sin registros resueltos</td></tr>';
            } else {
                tbody.innerHTML = anios.map(a => {
                    const d = porAnio[a];
                    return "<tr>" +
                        "<td><strong>" + a + "</strong></td>" +
                        "<td>" + d.aprobados + "</td>" +
                        "<td>" + d.denegados + "</td>" +
                        "<td>" + d.desistidos + "</td>" +
                        "<td><strong>" + d.total + "</strong></td>" +
                        "</tr>";
                }).join("");
            }
        }

        if (!window.Chart) return;

        // Gráfico por año
        const ctxAnio = getEl("grafico_r6_anio");
        if (ctxAnio) {
            if (chartR6Anio) {
                try { chartR6Anio.destroy(); } catch (e) {}
                chartR6Anio = null;
            }

            const labels = anios.map(String);
            const sumaEstados = anios.reduce((s, a) => s + porAnio[a].aprobados + porAnio[a].denegados + porAnio[a].desistidos + porAnio[a].otros, 0);
            const usarEstados = sumaEstados > 0;

            const datasets = [];
            if (usarEstados) {
                datasets.push({ label: "Aprobados", data: anios.map(a => porAnio[a].aprobados), backgroundColor: "#27ae60" });
                datasets.push({ label: "Denegados", data: anios.map(a => porAnio[a].denegados), backgroundColor: "#e74c3c" });
                datasets.push({ label: "Desistidos", data: anios.map(a => porAnio[a].desistidos), backgroundColor: "#f39c12" });
                if (totalOtros > 0) {
                    datasets.push({ label: "Resueltos (sin detalle)", data: anios.map(a => porAnio[a].otros), backgroundColor: "#95a5a6" });
                }
            } else {
                datasets.push({ label: "Resueltos", data: anios.map(a => porAnio[a].total), backgroundColor: "#9b59b6" });
            }

            chartR6Anio = new Chart(ctxAnio.getContext("2d"), {
                type: "bar",
                data: { labels: labels, datasets: datasets },
                options: {
                    responsive: true,
                    plugins: {
                        title: { display: true, text: "Resueltos por Año" },
                        legend: { position: "top" }
                    },
                    scales: {
                        x: { stacked: usarEstados },
                        y: { stacked: usarEstados, beginAtZero: true }
                    }
                }
            });
        }

        // Gráfico por tipo
        const ctxTipo = getEl("grafico_r6_tipo");
        if (ctxTipo) {
            if (chartR6Tipo) {
                try { chartR6Tipo.destroy(); } catch (e) {}
                chartR6Tipo = null;
            }

            const entries = Object.entries(porTipo)
                .filter(([, v]) => v > 0)
                .sort((a, b) => b[1] - a[1]);

            chartR6Tipo = new Chart(ctxTipo.getContext("2d"), {
                type: "doughnut",
                data: {
                    labels: entries.map(([k]) => k),
                    datasets: [{
                        data: entries.map(([, v]) => v),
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

    /* ---------- carga de indicadores.json ---------- */
    async function obtenerIndicadores() {
        const rutas = [
            "indicadores.json",
            "./indicadores.json",
            "datos/indicadores.json",
            "docs/indicadores.json"
        ];

        for (const ruta of rutas) {
            try {
                const resp = await fetch(ruta + "?t=" + Date.now(), { cache: "no-store" });
                if (!resp.ok) {
                    console.warn("[app.js] No se pudo cargar " + ruta + " (HTTP " + resp.status + ")");
                    continue;
                }

                const txt = await resp.text();
                if (!txt || !txt.trim()) {
                    console.warn("[app.js] " + ruta + " vacío");
                    continue;
                }

                try {
                    const data = JSON.parse(txt);
                    console.log("[app.js] indicadores.json cargado desde " + ruta);
                    return data;
                } catch (e) {
                    console.error("[app.js] JSON inválido en " + ruta + ": " + e.message);
                }
            } catch (e) {
                console.warn("[app.js] Error de red al cargar " + ruta + ": " + (e && e.message ? e.message : e));
            }
        }

        return null;
    }

    /* ---------- carga general ---------- */
    async function cargarDatos() {
        const data = await obtenerIndicadores();

        if (data) {
            setText("fecha", data.fecha_actualizacion || "Sin fecha");
        } else {
            setText("fecha", "Error al cargar indicadores.json");
        }

        const d = data || {};

        const generarDesgloseHTML = (estados) => {
            if (!estados || !Object.keys(estados).length) return "Sin desglose";
            return "<strong>Desglose:</strong> " +
                Object.entries(estados).map(([k, v]) => k + ": " + v).join(" | ");
        };

        /* --- R1 CDC Y GESTIÓN --- */
        try {
            if (d.r1_cdc) {
                const meta = d.r1_cdc.meta_anual || 9550;
                const resueltos = d.r1_cdc.resueltos_2026 || 0;
                const porcentaje = Math.min((resueltos / meta) * 100, 100).toFixed(2);

                const barra = getEl("barra-meta");
                if (barra) {
                    barra.style.width = porcentaje + "%";
                    barra.textContent = porcentaje + "%";
                }
                setText("resueltos-meta", resueltos);

                setText("c1", d.r1_cdc.c1_t2anios || 0);
                setText("c2", d.r1_cdc.c2_ssr || 0);
                setText("c3", d.r1_cdc.c3_volumen || 0);
                setText("c4", d.r1_cdc.c4_obras || 0);

                const tbody = getEl("tbody-regiones");
                if (tbody) {
                    tbody.innerHTML = "";
                    if (d.r1_cdc.por_region) {
                        Object.keys(d.r1_cdc.por_region).sort((a, b) => a - b).forEach(region => {
                            const r = d.r1_cdc.por_region[region];
                            const log = r.logrado || { "t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0 };
                            const mta = r.meta || { "t>2": 0, "SSR": 0, "Volumen": 0, "Obras": 0, "Total": 0 };

                            const avanceRegion = mta.Total > 0
                                ? ((log.Total / mta.Total) * 100).toFixed(1) + "%"
                                : "N/A";
                            const colorAvance = mta.Total > 0 && log.Total >= mta.Total ? "#27ae60" : "#333";

                            tbody.innerHTML += "<tr>" +
                                "<td><strong>" + region + "</strong></td>" +
                                "<td>" + log["t>2"] + " / " + mta["t>2"] + "</td>" +
                                "<td>" + log["Obras"] + " / " + mta["Obras"] + "</td>" +
                                "<td>" + log["SSR"] + " / " + mta["SSR"] + "</td>" +
                                "<td>" + log["Volumen"] + " / " + mta["Volumen"] + "</td>" +
                                "<td><strong>" + log["Total"] + " / " + mta["Total"] + "</strong></td>" +
                                '<td style="color:' + colorAvance + '; font-weight:bold;">' + avanceRegion + "</td>" +
                                "</tr>";
                        });
                    }
                }
            }
        } catch (e) {
            console.error("[R1] Error:", e);
        }

        /* --- R2 RECONSIDERACIONES --- */
        try {
            if (d.r2_reconsideraciones) {
                setText("r2_total", d.r2_reconsideraciones.total || 0);
                setText("r2_resueltos", d.r2_reconsideraciones.resueltos || 0);
                const el = getEl("r2_desglose");
                if (el) el.innerHTML = generarDesgloseHTML(d.r2_reconsideraciones.estados);
            }
        } catch (e) {
            console.error("[R2] Error:", e);
        }

        /* --- R3 Y R4 --- */
        try {
            if (!window.__R3_SSD_CALCULADO__) {
                setText("r3_informes", d.r3_informes || 0);
            }
            setText("r4_resoluciones", d.r4_resoluciones || 0);
        } catch (e) {
            console.error("[R3/R4] Error:", e);
        }

        /* --- R6 --- */
        try {
            await inicializarR6(d);
        } catch (e) {
            console.error("[R6] Error general:", e);
        }

        /* --- R8 OBRAS (VP y VC) --- */
        try {
            if (d.r8_obras) {
                const vp = d.r8_obras.VP || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
                setText("r8_vp_total", vp.total);
                setText("r8_vp_res", vp.resueltos);
                setText("r8_vp_pen", vp.pendientes);
                const elVp = getEl("r8_vp_estados");
                if (elVp) elVp.innerHTML = generarDesgloseHTML(vp.estados);

                const vc = d.r8_obras.VC || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
                setText("r8_vc_total", vc.total);
                setText("r8_vc_res", vc.resueltos);
                setText("r8_vc_pen", vc.pendientes);
                const elVc = getEl("r8_vc_estados");
                if (elVc) elVc.innerHTML = generarDesgloseHTML(vc.estados);
            }
        } catch (e) {
            console.error("[R8] Error:", e);
        }

        /* --- R9 DP --- */
        try {
            if (d.r9_dp) {
                setText("r9_total", d.r9_dp.total);
                setText("r9_res", d.r9_dp.resueltos);
                setText("r9_pen", d.r9_dp.pendientes);
                const el = getEl("r9_estados");
                if (el) el.innerHTML = generarDesgloseHTML(d.r9_dp.estados);
            }
        } catch (e) {
            console.error("[R9] Error:", e);
        }

        /* --- R11 TRASLADOS (VT y VPC) --- */
        try {
            if (d.r11_traslados) {
                const vt = d.r11_traslados.VT || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
                setText("r11_vt_total", vt.total);
                setText("r11_vt_res", vt.resueltos);
                setText("r11_vt_pen", vt.pendientes);
                const elVt = getEl("r11_vt_estados");
                if (elVt) elVt.innerHTML = generarDesgloseHTML(vt.estados);

                const vpc = d.r11_traslados.VPC || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
                setText("r11_vpc_total", vpc.total);
                setText("r11_vpc_res", vpc.resueltos);
                setText("r11_vpc_pen", vpc.pendientes);
                const elVpc = getEl("r11_vpc_estados");
                if (elVpc) elVpc.innerHTML = generarDesgloseHTML(vpc.estados);
            }
        } catch (e) {
            console.error("[R11] Error:", e);
        }
    }

    /* ---------- inicio ---------- */
    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", cargarDatos);
    } else {
        cargarDatos();
    }

})();
