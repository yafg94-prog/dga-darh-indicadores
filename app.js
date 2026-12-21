/* =========================================================
   Dashboard Sábana S2 (Data Lake DARH) - app.js completo
   ========================================================= */
(function () {
    "use strict";

    let chartR6Anio = null;
    let chartR6Tipo = null;

    let r6Records = [];
    let r6Mode = "none";
    let r6AggPorAnio = {};
    let r6AggPorTipo = {};
    let r6AggPorRegion = {};

    let excel2026ByType = {};

    // PT adicional 2026
    let ptData2026 = { total: 0, porRegion: {}, porEstado: {} };

    // Base R1
    let r1Base = { meta: 9550, c1: 0, c2: 0, c3: 0, c4: 0, porRegion: {} };
    let totalR1ConPT = 0;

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

    /* ---------- CSV parser ---------- */
    function detectarDelimitadorCSV(texto) {
        const primeraLinea = (texto.split(/\r?\n/)[0] || "");
        const conteo = { ";": 0, "\t": 0, ",": 0, "|": 0 };
        for (const ch of primeraLinea) {
            if (ch in conteo) conteo[ch]++;
        }
        const ordenado = Object.entries(conteo).sort((a, b) => b[1] - a[1]);
        return ordenado[0][1] > 0 ? ordenado[0][0] : ";";
    }

    function parseCSVApp(texto, delimitador) {
        if (!texto) return [];
        if (texto.charCodeAt(0) === 0xFEFF) texto = texto.slice(1);

        const filas = [];
        let fila = [];
        let campo = "";
        let enComillas = false;

        for (let i = 0; i < texto.length; i++) {
            const ch = texto[i];
            if (enComillas) {
                if (ch === '"') {
                    if (texto[i + 1] === '"') { campo += '"'; i++; }
                    else enComillas = false;
                } else campo += ch;
            } else {
                if (ch === '"') enComillas = true;
                else if (ch === delimitador) { fila.push(campo); campo = ""; }
                else if (ch === "\n") {
                    fila.push(campo); campo = "";
                    if (fila.length > 1 || fila[0] !== "") filas.push(fila);
                    fila = [];
                } else if (ch !== "\r") campo += ch;
            }
        }
        if (campo.length > 0 || fila.length > 0) {
            fila.push(campo);
            if (fila.length > 1 || fila[0] !== "") filas.push(fila);
        }

        if (filas.length < 2) return [];

        const headers = filas[0].map(h => claveCol(h));
        const data = [];

        for (let f = 1; f < filas.length; f++) {
            const cols = filas[f];
            if (cols.length === 1 && !cols[0].trim()) continue;
            const obj = {};
            for (let c = 0; c < headers.length; c++) {
                obj[headers[c]] = cols[c] !== undefined ? limpiar(cols[c]) : "";
            }
            data.push(obj);
        }
        return data;
    }

    /* ---------- estados ---------- */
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

    function etiquetaEstadoFemenina(resultado) {
        if (resultado === "APROBADO") return "Aprobada";
        if (resultado === "DENEGADO") return "Denegada";
        if (resultado === "DESISTIDO") return "Desistida";
        if (resultado === "RESUELTO") return "Resuelta";
        return resultado || "Otro";
    }

    /* ---------- fechas ---------- */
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

        let m = txt.match(/\b(19|20)\d{2}\b/);
        if (m) return Number(m[0]);

        const d = new Date(txt);
        if (!isNaN(d.getFullYear()) && d.getFullYear() >= 1900 && d.getFullYear() <= 2100) {
            return d.getFullYear();
        }
        return null;
    }

    function normalizarNumeroClave(valor) {
        const s = limpiar(valor).toUpperCase();
        if (!s) return "";
        return /^\d+$/.test(s) ? String(Number(s)) : s;
    }

    function normalizarFechaClave(valor) {
        if (valor === null || valor === undefined || valor === "") return "";

        if (typeof valor === "number") {
            if (valor > 20000 && valor < 60000) {
                const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(valor) * 86400000);
                const y = d.getUTCFullYear();
                const m = String(d.getUTCMonth() + 1).padStart(2, "0");
                const day = String(d.getUTCDate()).padStart(2, "0");
                return `${y}-${m}-${day}`;
            }
            if (valor >= 1900 && valor <= 2100) return String(valor);
        }

        if (valor instanceof Date && !isNaN(valor.getTime())) {
            const y = valor.getUTCFullYear();
            const m = String(valor.getUTCMonth() + 1).padStart(2, "0");
            const day = String(valor.getUTCDate()).padStart(2, "0");
            return `${y}-${m}-${day}`;
        }

        const txt = limpiar(valor);
        if (!txt) return "";

        let m = txt.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
        if (m) {
            const day = String(Number(m[1])).padStart(2, "0");
            const mes = String(Number(m[2])).padStart(2, "0");
            return `${m[3]}-${mes}-${day}`;
        }

        m = txt.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
        if (m) {
            const mes = String(Number(m[2])).padStart(2, "0");
            const day = String(Number(m[3])).padStart(2, "0");
            return `${m[1]}-${mes}-${day}`;
        }

        return txt.toUpperCase();
    }

    /* ---------- Regiones PT -> código 1..16 ---------- */
    function obtenerCodigoRegionPT(row, codigoExp) {
        const cod = norm(codigoExp || row["CODIGOEXPEDIENTE"] || row["CODIGO EXPEDIENTE"] || "");
        let m = cod.match(/^PT[-_]?(\d{2})/);
        if (m) {
            const num = Number(m[1]);
            if (num >= 1 && num <= 16) return String(num);
        }

        const reg = norm(row["REGION"] || row["REGIÓN"] || row["REGION_"] || "");
        const map = {
            "TARAPACA": "1",
            "ANTOFAGASTA": "2",
            "ATACAMA": "3",
            "COQUIMBO": "4",
            "VALPARAISO": "5",
            "OHIGGINS": "6",
            "O HIGGINS": "6",
            "MAULE": "7",
            "BIO BIO": "8",
            "BIOBIO": "8",
            "DE LA ARAUCANIA": "9",
            "ARAUCANIA": "9",
            "LOS LAGOS": "10",
            "AYSEN": "11",
            "MAGALLANES": "12",
            "METROPOLITANA": "13",
            "LOS RIOS": "14",
            "ARICA Y PARINACOTA": "15",
            "ARICA": "15",
            "NUBLE": "16",
            "ÑUBLE": "16"
        };
        for (const k in map) {
            if (reg.includes(k)) return map[k];
        }
        return "0";
    }

    function codigoRegionDesdeNombre(regionName) {
        const s = norm(regionName || "");
        let m = s.match(/^REGION\s*(\d{1,2})/);
        if (m) return String(Number(m[1]));
        m = s.match(/^(\d{1,2})$/);
        if (m) return String(Number(m[1]));

        const map = {
            "TARAPACA": "1",
            "ANTOFAGASTA": "2",
            "ATACAMA": "3",
            "COQUIMBO": "4",
            "VALPARAISO": "5",
            "OHIGGINS": "6",
            "O HIGGINS": "6",
            "MAULE": "7",
            "BIO BIO": "8",
            "BIOBIO": "8",
            "DE LA ARAUCANIA": "9",
            "ARAUCANIA": "9",
            "LOS LAGOS": "10",
            "AYSEN": "11",
            "MAGALLANES": "12",
            "METROPOLITANA": "13",
            "LOS RIOS": "14",
            "ARICA Y PARINACOTA": "15",
            "ARICA": "15",
            "NUBLE": "16",
            "ÑUBLE": "16"
        };
        for (const k in map) {
            if (s.includes(k)) return map[k];
        }
        return null;
    }

    /* ---------- Carga y proceso de PT 2026 ---------- */
    async function cargarFilasExcelPT() {
        if (!window.XLSX || !XLSX.read) {
            console.warn("[PT] SheetJS no disponible.");
            return null;
        }

        const rutas = [
            "Reporte_Expedientes_PT_2026-12-18.xlsx",
            "./Reporte_Expedientes_PT_2026-12-18.xlsx",
            "datos/Reporte_Expedientes_PT_2026-12-18.xlsx"
        ];

        for (const ruta of rutas) {
            try {
                const resp = await fetch(ruta, { cache: "no-store" });
                if (!resp.ok) continue;

                const buf = await resp.arrayBuffer();
                if (!buf || buf.byteLength < 100) continue;

                const wb = XLSX.read(buf, { type: "array", cellDates: true });
                if (!wb || !wb.SheetNames || !wb.SheetNames.length) continue;

                let ws = wb.Sheets["Reporte"] || wb.Sheets[wb.SheetNames[0]];
                if (!ws) continue;

                const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
                if (rows && rows.length) {
                    console.log("[PT] Planilla PT cargada desde " + ruta + " (" + rows.length + " filas)");
                    return rows;
                }
            } catch (e) {
                console.warn("[PT] No se pudo leer " + ruta + ": " + (e && e.message ? e.message : e));
            }
        }
        return null;
    }

    function procesarPT2026(rows) {
        ptData2026 = { total: 0, porRegion: {}, porEstado: {} };
        if (!rows || !rows.length) return;

        const headers = Object.keys(rows[0] || {});
        const findCol = (re) => headers.find(h => re.test(claveCol(h)));

        const cCod = findCol(/CODIGO.*EXPEDIENTE|CODIGOEXP/) || headers[1];
        const cEstado = findCol(/SITUACION.*ESTADO|ESTADO$/) || headers[15];
        const cFechaM = findCol(/FECHA.*APRUEBA|FECHA.*DENIEGA|FECHA.*DESISTE/) || headers[12];
        const cFechaO = findCol(/FECHA.*RECURSO/) || headers[14];

        const unique = new Set();
        let total = 0;
        const porRegion = {};
        const porEstado = { APROBADO: 0, DENEGADO: 0, DESISTIDO: 0 };

        for (const row of rows) {
            const estadoTxt = norm(row[cEstado] || "");
            let res = null;
            if (/APROBAD|ACOGID|FAVORABLE/.test(estadoTxt)) res = "APROBADO";
            else if (/DENEGAD|RECHAZAD|INADMISIB/.test(estadoTxt)) res = "DENEGADO";
            else if (/DESISTID/.test(estadoTxt)) res = "DESISTIDO";
            if (!res) continue;

            const codigoExp = limpiar(row[cCod] || "");
            let anio = extraerAnioDeValor(row[cFechaM]);
            if (!anio) anio = extraerAnioDeValor(row[cFechaO]);
            if (Number(anio) !== 2026) continue;

            const key = norm(codigoExp) || ("SIN_COD_" + total);
            if (unique.has(key)) continue;
            unique.add(key);

            total++;
            porEstado[res] = (porEstado[res] || 0) + 1;

            const regCode = obtenerCodigoRegionPT(row, codigoExp);
            porRegion[regCode] = (porRegion[regCode] || 0) + 1;
        }

        ptData2026 = { total, porRegion, porEstado };
        console.log("[PT] Resueltos PT 2026 únicos:", ptData2026);
    }

    async function inicializarPT() {
        const rows = await cargarFilasExcelPT();
        if (rows) procesarPT2026(rows);
    }

    /* ---------- R1 con base + PT ---------- */
    function renderR1(d) {
        if (!d || !d.r1_cdc) return;

        const r = d.r1_cdc;
        r1Base.meta = Number(r.meta_anual) || 9550;
        r1Base.c1 = Number(r.c1_t2anios) || 0;
        r1Base.c2 = Number(r.c2_ssr) || 0;
        r1Base.c3 = Number(r.c3_volumen) || 0;
        r1Base.c4 = Number(r.c4_obras) || 0;
        r1Base.porRegion = r.por_region || {};

        const sumaComp = r1Base.c1 + r1Base.c2 + r1Base.c3 + r1Base.c4;
        let baseTotal = sumaComp;
        if (baseTotal === 0) {
            Object.values(r1Base.porRegion).forEach(x => {
                baseTotal += Number((x && x.logrado && x.logrado.Total) || 0) || 0;
            });
        }

        totalR1ConPT = baseTotal + (ptData2026.total || 0);
        const meta = r1Base.meta || 9550;
        const pct = Math.min((totalR1ConPT / meta) * 100, 100).toFixed(2);

        // Número grande y avance
        const elGrande = getEl("r1_resultado_grande");
        if (elGrande) elGrande.textContent = fmtNum(totalR1ConPT);
        const elAvanceGrande = getEl("r1_avance_grande");
        if (elAvanceGrande) elAvanceGrande.textContent = pct + "% de avance (Meta " + fmtNum(meta) + ")";

        const barra = getEl("barra-meta");
        if (barra) {
            barra.style.width = pct + "%";
            barra.textContent = pct + "%";
        }
        setText("resueltos-meta", fmtNum(totalR1ConPT));

        setText("c1", fmtNum(r1Base.c1));
        setText("c2", fmtNum(r1Base.c2));
        setText("c3", fmtNum(r1Base.c3));
        setText("c4", fmtNum(r1Base.c4));
        setText("c5", fmtNum(ptData2026.total || 0));

        // Alinear R4 con R1
        setText("r4_resoluciones", fmtNum(totalR1ConPT));

        const tbody = getEl("tbody-regiones");
        const tfoot = getEl("tfoot-regiones");
        if (!tbody) return;

        const regionesSet = new Set([
            ...Object.keys(r1Base.porRegion || {}),
            ...Object.keys(ptData2026.porRegion || {})
        ]);

        const regionesOrdenadas = [...regionesSet].sort((a, b) => {
            const na = Number(a);
            const nb = Number(b);
            if (!isNaN(na) && !isNaN(nb)) return na - nb;
            return String(a).localeCompare(String(b));
        });

        tbody.innerHTML = "";

        let sumT2Log = 0, sumT2Meta = 0;
        let sumObLog = 0, sumObMeta = 0;
        let sumSsrLog = 0, sumSsrMeta = 0;
        let sumVolLog = 0, sumVolMeta = 0;
        let sumPt = 0;
        let sumTotLog = 0, sumTotMeta = 0;

        regionesOrdenadas.forEach(region => {
            const rData = (r1Base.porRegion && r1Base.porRegion[region]) || {};
            const log = rData.logrado || {};
            const mta = rData.meta || {};

            const t2Log = Number(log["t>2"]) || 0;
            const t2Meta = Number(mta["t>2"]) || 0;
            const obLog = Number(log["Obras"]) || 0;
            const obMeta = Number(mta["Obras"]) || 0;
            const ssrLog = Number(log["SSR"]) || 0;
            const ssrMeta = Number(mta["SSR"]) || 0;
            const volLog = Number(log["Volumen"]) || 0;
            const volMeta = Number(mta["Volumen"]) || 0;

            const baseTotalReg = Number(log.Total) || 0;
            const ptRegion = Number((ptData2026.porRegion && ptData2026.porRegion[region]) || 0);
            const totalReg = baseTotalReg + ptRegion;
            const metaReg = Number(mta.Total) || 0;

            sumT2Log += t2Log; sumT2Meta += t2Meta;
            sumObLog += obLog; sumObMeta += obMeta;
            sumSsrLog += ssrLog; sumSsrMeta += ssrMeta;
            sumVolLog += volLog; sumVolMeta += volMeta;
            sumPt += ptRegion;
            sumTotLog += totalReg; sumTotMeta += metaReg;

            const avanceRegion = metaReg > 0 ? ((totalReg / metaReg) * 100).toFixed(1) + "%" : "N/A";
            const colorAvance = metaReg > 0 && totalReg >= metaReg ? "#27ae60" : "#333";

            tbody.innerHTML += `<tr>
                <td><strong>${region}</strong></td>
                <td>${t2Log} / ${t2Meta}</td>
                <td>${obLog} / ${obMeta}</td>
                <td>${ssrLog} / ${ssrMeta}</td>
                <td>${volLog} / ${volMeta}</td>
                <td>${ptRegion}</td>
                <td><strong>${totalReg} / ${metaReg}</strong></td>
                <td style="color:${colorAvance}; font-weight:bold;">${avanceRegion}</td>
            </tr>`;
        });

        // Fila total general
        if (tfoot) {
            const pctGlobal = sumTotMeta > 0 ? ((sumTotLog / sumTotMeta) * 100).toFixed(1) + "%" : "N/A";
            tfoot.innerHTML = `<tr>
                <td>TOTAL GENERAL</td>
                <td>${sumT2Log} / ${sumT2Meta}</td>
                <td>${sumObLog} / ${sumObMeta}</td>
                <td>${sumSsrLog} / ${sumSsrMeta}</td>
                <td>${sumVolLog} / ${sumVolMeta}</td>
                <td>${sumPt}</td>
                <td>${sumTotLog} / ${sumTotMeta}</td>
                <td style="color:#27ae60;">${pctGlobal}</td>
            </tr>`;
        }
    }

    /* ---------- lectura Excel para R6 ---------- */
    async function cargarFilasExcelR6() {
        if (!window.XLSX || !XLSX.read) return null;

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

                for (const nombreHoja of wb.SheetNames) {
                    const ws = wb.Sheets[nombreHoja];
                    if (!ws) continue;

                    const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
                    if (!rows || !rows.length) continue;

                    const hstr = Object.keys(rows[0]).map(claveCol).join("|");
                    if (/ESTADO|RESULTADO|SITUACION|DICTAMEN|FALLO|DECISION|RESOLUCION/.test(hstr)) {
                        console.log('[Excel] datos_darh.xlsx cargado (hoja "' + nombreHoja + '", ' + rows.length + " filas)");
                        return rows;
                    }
                }

                const ws0 = wb.Sheets[wb.SheetNames[0]];
                const rows0 = XLSX.utils.sheet_to_json(ws0, { defval: "" });
                if (rows0 && rows0.length) {
                    console.log("[Excel] Usando primera hoja de datos_darh.xlsx (" + rows0.length + " filas)");
                    return rows0;
                }
            } catch (e) {}
        }
        return null;
    }

    function initExcelBucket() {
        return { resueltos_2026: 0, estados_2026: {} };
    }

    function procesarFilasExcelR6(rows) {
        r6Records = [];
        excel2026ByType = {
            VP: initExcelBucket(),
            VC: initExcelBucket(),
            VT: initExcelBucket(),
            VPC: initExcelBucket(),
            DP: initExcelBucket(),
            OTROS: initExcelBucket()
        };

        if (!rows || !rows.length) return;

        const headers = Object.keys(rows[0] || {});
        const findCols = (re) => headers.filter(h => re.test(claveCol(h)));

        const colsEstado = findCols(/ESTADO|RESULTADO|SITUACION|DICTAMEN|FALLO|DECISION/);
        const colsCodigoExp = findCols(/CODIGO.*EXP|COD.*EXP|EXPEDIENTE|^CODIGO$|^COD$/);
        const colsFechaRes = findCols(/FECHA.*(RESOL|RESUEL|DICTAMEN|TERMINO|CIERRE|FIN)/);
        const colsFechaGen = findCols(/FECHA/);
        const colsTipo = findCols(/TIPO|CODIGO|COD|MATERIA|PROCESO|ASUNTO|CLASIFICACION|SUBTIPO|EXPEDIENTE/);
        const colsRegion = findCols(/REGION|ZONA|PROVINCIA|TERRITORIO/);
        const colsAnio = findCols(/^(ANO|ANIO|YEAR|PERIODO)$/);

        let colL = null;
        const colsNumRes = findCols(/NUMERO.*R|NUMERO.*RES|NRO.*RES|NUM.*RESOL/);
        if (colsNumRes.length > 0) colL = colsNumRes[0];
        else if (headers.length > 11) colL = headers[11];

        let colM = null;
        const colsFechaResM = findCols(/FECHA.*RES|FECHA.*RESOL|FECHA.*DICTAMEN/);
        if (colsFechaResM.length > 0) colM = colsFechaResM[0];
        else if (headers.length > 12) colM = headers[12];

        const colA = headers.length > 0 ? headers[0] : null;

        const uniqueMapR6 = new Map();
        const uniqueMapEx2026 = new Map();

        for (let idx = 0; idx < rows.length; idx++) {
            const row = rows[idx];

            const estadoTxt = colsEstado.map(c => row[c]).join(" ");
            const resultado = clasificarEstadoResuelto(estadoTxt);

            let codigoExp = colA ? limpiar(row[colA]) : "";
            if (!codigoExp) {
                for (const c of colsCodigoExp) {
                    const v = limpiar(row[c]);
                    if (v) { codigoExp = v; break; }
                }
            }

            const numeroRaw = colL ? row[colL] : "";
            const fechaResRaw = colM ? row[colM] : "";

            const numKey = normalizarNumeroClave(numeroRaw);
            const fechaKey = normalizarFechaClave(fechaResRaw);

            let anio = extraerAnioDeValor(fechaResRaw);
            if (!anio) {
                for (const c of colsFechaRes) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            }
            if (!anio) {
                for (const c of colsAnio) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            }
            if (!anio) {
                for (const c of colsFechaGen) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            }

            let tipo = "OTROS";
            const codNorm = norm(codigoExp);
            const mCod = codNorm.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|DP|VE|VD|SSR)\b/);
            if (mCod) {
                tipo = mCod[1];
            } else {
                const tipoTxt = norm(colsTipo.map(c => row[c]).join(" "));
                const mTipo = tipoTxt.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|DP|VE|VD|SSR)\b/);
                if (mTipo) tipo = mTipo[1];
            }

            let region = "";
            for (const c of colsRegion) {
                const v = limpiar(row[c]);
                if (v) { region = v.toUpperCase(); break; }
            }
            if (!region) region = "SIN REGIÓN";
            else if (/^\d+$/.test(region)) region = "REGIÓN " + region;

            let r6Key;
            if (numKey && fechaKey) r6Key = numKey + "-" + fechaKey;
            else if (numKey) r6Key = numKey + "-SIN_FECHA";
            else if (codigoExp) r6Key = "EXP|" + norm(codigoExp);
            else r6Key = "ROW|" + idx;

            if (uniqueMapR6.has(r6Key)) {
                const ex = uniqueMapR6.get(r6Key);
                if (!ex.resultado && resultado) ex.resultado = resultado;
                if (!ex.anio && anio) ex.anio = anio;
                if ((!ex.tipo || ex.tipo === "OTROS") && tipo !== "OTROS") ex.tipo = tipo;
                if ((!ex.region || ex.region === "SIN REGIÓN") && region) ex.region = region;
            } else {
                uniqueMapR6.set(r6Key, {
                    anio: anio,
                    tipo: tipo,
                    region: region,
                    resultado: resultado
                });
            }

            let oldKey = [norm(codigoExp), fechaKey || norm(fechaResRaw), numKey].join("|");
            if (!codigoExp && !fechaKey && !numKey) oldKey = "ROW|" + idx;

            if (!uniqueMapEx2026.has(oldKey)) {
                uniqueMapEx2026.set(oldKey, {
                    anio: anio,
                    tipo: tipo,
                    region: region,
                    resultado: resultado
                });
            } else {
                const ex2 = uniqueMapEx2026.get(oldKey);
                if (!ex2.resultado && resultado) ex2.resultado = resultado;
            }
        }

        for (const rec of uniqueMapR6.values()) {
            if (!rec.resultado || !rec.anio) continue;
            r6Records.push({
                anio: rec.anio,
                tipo: rec.tipo,
                region: rec.region,
                resultado: rec.resultado
            });
        }

        for (const rec of uniqueMapEx2026.values()) {
            if (!rec.resultado || Number(rec.anio) !== 2026) continue;

            let bucket = rec.tipo;
            if (bucket === "PT") bucket = "DP";
            if (!excel2026ByType[bucket]) bucket = "OTROS";

            excel2026ByType[bucket].resueltos_2026++;
            const lbl = etiquetaEstadoFemenina(rec.resultado);
            excel2026ByType[bucket].estados_2026[lbl] =
                (excel2026ByType[bucket].estados_2026[lbl] || 0) + 1;
        }
    }

    /* ---------- fallback JSON R6 ---------- */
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

    async function inicializarR6(data) {
        r6Records = [];
        r6Mode = "none";
        r6AggPorAnio = {};
        r6AggPorTipo = {};
        r6AggPorRegion = {};

        let rows = null;
        try {
            rows = await cargarFilasExcelR6();
        } catch (e) {}

        if (rows && rows.length) {
            try {
                procesarFilasExcelR6(rows);
            } catch (e) {
                r6Records = [];
            }
        }
        if (r6Records.length > 0) r6Mode = "records";

        if (r6Mode === "none" && data && data.r6_resueltos) {
            const r6 = data.r6_resueltos;
            try {
                const lista =
                    Array.isArray(r6) ? r6 :
                    Array.isArray(r6.registros) ? r6.registros :
                    Array.isArray(r6.detalle) ? r6.detalle :
                    Array.isArray(r6.expedientes) ? r6.expedientes :
                    Array.isArray(r6.datos) ? r6.datos : [];

                const mapJson = new Map();

                for (let idx = 0; idx < lista.length; idx++) {
                    const item = lista[idx];
                    const estadoTxt = obtenerProp(item, [
                        "estado", "situacion", "estado_expediente",
                        "resultado", "estado_final", "estado_tramite", "resultado_final"
                    ]);
                    const clasif = clasificarEstadoResuelto(estadoTxt);

                    const codigo = limpiar(obtenerProp(item, [
                        "codigo_expediente", "codigo", "cod", "expediente", "nro_expediente", "num_proceso", "nro_proceso"
                    ]));
                    const numero = limpiar(obtenerProp(item, ["numero_resolucion", "numero", "nro", "n°", "num"]));
                    const fecha = limpiar(obtenerProp(item, [
                        "fecha_resolucion", "fecha_resuelto", "fecha_termino",
                        "fecha_dictamen", "fecha", "fecha_doc", "f_doc"
                    ]));

                    const numKey = normalizarNumeroClave(numero);
                    const fechaKey = normalizarFechaClave(fecha);

                    let key;
                    if (numKey && fechaKey) key = numKey + "-" + fechaKey;
                    else if (numKey) key = numKey + "-SIN_FECHA";
                    else if (codigo) key = "EXP|" + norm(codigo);
                    else key = "ROW|" + idx;

                    if (mapJson.has(key)) {
                        const ex = mapJson.get(key);
                        if (!ex.resultado && clasif) ex.resultado = clasif;
                        continue;
                    }

                    const anio = extraerAnioDeValor(fecha) ||
                                 extraerAnioDeValor(obtenerProp(item, ["anio", "año", "year", "periodo"]));

                    const tipoTxt = norm(codigo + " " + obtenerProp(item, [
                        "tipo", "codigo", "cod", "materia", "proceso", "asunto", "clasificacion"
                    ]));
                    const mTipo = tipoTxt.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|DP|VE|VD|SSR)\b/);

                    let region = limpiar(obtenerProp(item, [
                        "region", "region_ssd", "nom_region", "nombre_region", "zona"
                    ])).toUpperCase();
                    if (!region) region = "SIN REGIÓN";

                    mapJson.set(key, {
                        anio: anio,
                        tipo: mTipo ? mTipo[1] : "OTROS",
                        region: region,
                        resultado: clasif
                    });
                }

                for (const rec of mapJson.values()) {
                    if (!rec.resultado || !rec.anio) continue;
                    r6Records.push(rec);
                }
            } catch (e) {}
            if (r6Records.length > 0) r6Mode = "records";
        }

        if (r6Mode === "none" && data && data.r6_resueltos) {
            try {
                procesarR6Json(data.r6_resueltos);
                if (Object.keys(r6AggPorAnio).length || Object.keys(r6AggPorTipo).length) {
                    r6Mode = "agg";
                }
            } catch (e) {}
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

    /* ---------- Plugin para mostrar total por barra en R6 ---------- */
    const r6TotalLabelsPlugin = {
        id: 'r6TotalLabels',
        afterDatasetsDraw(chart) {
            const { ctx, data } = chart;
            const n = data.labels ? data.labels.length : 0;
            if (!n) return;

            ctx.save();
            ctx.font = 'bold 11px Segoe UI';
            ctx.fillStyle = '#003366';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'bottom';

            for (let i = 0; i < n; i++) {
                let suma = 0;
                for (let di = 0; di < data.datasets.length; di++) {
                    suma += Number(data.datasets[di].data[i]) || 0;
                }
                if (suma <= 0) continue;
                const x = chart.scales.x.getPixelForValue(i);
                const yTop = chart.scales.y.getPixelForValue(suma);
                const texto = suma.toLocaleString('es-CL');
                ctx.fillText(texto, x, yTop - 4);
            }
            ctx.restore();
        }
    };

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

        // ALINEACIÓN R6 2026 CON R1
        const base2026Total = (r1Base.c1 + r1Base.c2 + r1Base.c3 + r1Base.c4) || 0;
        const ptTotal = ptData2026.total || 0;
        const targetGlobal2026 = totalR1ConPT || (base2026Total + ptTotal);

        if (filtroRegion === "TODAS") {
            if (targetGlobal2026 > 0) {
                const ex2026 = porAnio[2026] || { aprobados: 0, denegados
