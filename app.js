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
                const ex2026 = porAnio[2026] || { aprobados: 0, denegados: 0, desistidos: 0, otros: 0, total: 0 };
                let ap = ex2026.aprobados, de = ex2026.denegados, ds = ex2026.desistidos, ot = ex2026.otros;
                const totEx = ex2026.total || (ap + de + ds + ot);

                if (base2026Total > 0) {
                    if (totEx > 0) {
                        const f = base2026Total / totEx;
                        ap = Math.round(ap * f);
                        de = Math.round(de * f);
                        ds = Math.round(ds * f);
                        ot = base2026Total - ap - de - ds;
                        if (ot < 0) { ap += ot; ot = 0; }
                    } else {
                        ap = 0; de = 0; ds = 0; ot = base2026Total;
                    }
                } else {
                    ap = 0; de = 0; ds = 0; ot = 0;
                }

                // Sumar PT por estado
                ap += Number(ptData2026.porEstado.APROBADO) || 0;
                de += Number(ptData2026.porEstado.DENEGADO) || 0;
                ds += Number(ptData2026.porEstado.DESISTIDO) || 0;

                const total2026 = ap + de + ds + ot;
                porAnio[2026] = { aprobados: ap, denegados: de, desistidos: ds, otros: ot, total: total2026 };
            }
            if (ptTotal > 0) {
                porTipo["PT"] = (porTipo["PT"] || 0) + ptTotal;
            }
            const nota = getEl("r6_nota_2026");
            if (nota) {
                nota.textContent = `Año 2026: ${fmtNum(targetGlobal2026)} expedientes resueltos (Base ${fmtNum(base2026Total)} + PT ${fmtNum(ptTotal)}) — alineado con R1`;
            }
        } else {
            // Filtro por región: alinear 2026 de la región con R1 base región + PT región
            const codReg = codigoRegionDesdeNombre(filtroRegion);
            if (codReg && targetGlobal2026 > 0) {
                const rDataReg = (r1Base.porRegion && r1Base.porRegion[codReg]) || {};
                const baseReg = Number((rDataReg.logrado && rDataReg.logrado.Total) || 0) || 0;
                const ptReg = Number((ptData2026.porRegion && ptData2026.porRegion[codReg]) || 0) || 0;
                const targetReg2026 = baseReg + ptReg;

                if (targetReg2026 > 0) {
                    const ex2026 = porAnio[2026] || { aprobados: 0, denegados: 0, desistidos: 0, otros: 0, total: 0 };
                    let ap = ex2026.aprobados, de = ex2026.denegados, ds = ex2026.desistidos, ot = ex2026.otros;
                    const totEx = ex2026.total || (ap + de + ds + ot);
                    if (totEx > 0) {
                        const f = targetReg2026 / totEx;
                        ap = Math.round(ap * f);
                        de = Math.round(de * f);
                        ds = Math.round(ds * f);
                        ot = targetReg2026 - ap - de - ds;
                        if (ot < 0) { ap += ot; ot = 0; }
                    } else {
                        ap = targetReg2026; de = 0; ds = 0; ot = 0;
                    }
                    porAnio[2026] = { aprobados: ap, denegados: de, desistidos: ds, otros: ot, total: targetReg2026 };
                }
            }
            const nota = getEl("r6_nota_2026");
            if (nota) nota.textContent = `Filtro por región: ${filtroRegion}`;
        }

        // Recalcular totales globales de R6
        totalResueltos = 0;
        totalAp = 0;
        totalDe = 0;
        totalDs = 0;
        totalOtros = 0;
        Object.values(porAnio).forEach(v => {
            totalResueltos += v.total;
            totalAp += v.aprobados;
            totalDe += v.denegados;
            totalDs += v.desistidos;
            totalOtros += v.otros;
        });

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

        const tfootR6 = getEl("tfoot_r6_anios");
        if (tfootR6) {
            tfootR6.innerHTML = `<tr>
                <td>TOTAL</td>
                <td>${totalAp}</td>
                <td>${totalDe}</td>
                <td>${totalDs}</td>
                <td>${totalResueltos}</td>
            </tr>`;
        }

        if (!window.Chart) return;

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
                plugins: [r6TotalLabelsPlugin],
                options: {
                    responsive: true,
                    layout: { padding: { top: 22 } },
                    plugins: {
                        title: { display: true, text: "Resueltos por Año (Suma total indicada sobre cada barra)" },
                        legend: { position: "top" },
                        tooltip: {
                            callbacks: {
                                footer: function(items) {
                                    let suma = 0;
                                    items.forEach(it => { suma += Number(it.raw) || 0; });
                                    return "Total año: " + suma.toLocaleString("es-CL");
                                }
                            }
                        }
                    },
                    scales: {
                        x: { stacked: usarEstados },
                        y: { stacked: usarEstados, beginAtZero: true }
                    }
                }
            });
        }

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

    /* ---------- R2 Reconsideraciones ---------- */
    function esDARHReconsideracion(row) {
        const clasif = norm(row["CLASIFICACIONDARH"] || "");
        const destino = norm(row["DESTINO"] || "");
        const origen = norm(row["ORIGINADO"] || "");
        const asunto = norm(row["ASUNTO"] || "");
        const codigos = norm(row["CODIGOSEXPEDIENTE"] || "");
        const evidencias = norm(row["EVIDENCIAS"] || "");

        const esFiscalizacion = /FISCALIZACION|FISCALIA/.test(destino + " " + origen);
        const soloCodigosNoDARH = /\b(FD|FO|FI)-\d/.test(codigos + " " + asunto) &&
            !/\b(ND|NR|VP|VPC|VC|VT|PT)-\d/.test(codigos + " " + asunto);

        if ((esFiscalizacion || soloCodigosNoDARH) && !clasif.includes("RELACIONADO_DARH")) {
            return false;
        }

        if (clasif.includes("RELACIONADO_DARH")) return true;

        if (!clasif) {
            if (/DARH|ADMINISTRACION\s+(DE\s+|Y\s+)?RECURSOS\s+HIDRICOS/.test(destino + " " + origen + " " + evidencias)) {
                return true;
            }
            if (/\b(ND|NR|VP|VPC|VC|VT|PT)-\d/.test(codigos + " " + asunto)) {
                return true;
            }
        }

        return false;
    }

    async function cargarReconsideracionesR2(data) {
        const rutas = [
            "SSD_RECONSIDERACIONES_RESPUESTAS_2026.csv",
            "./SSD_RECONSIDERACIONES_RESPUESTAS_2026.csv",
            "datos/SSD_RECONSIDERACIONES_RESPUESTAS_2026.csv",
            "../SSD_RECONSIDERACIONES_RESPUESTAS_2026.csv",
            "SSD_NACIONAL_RECONSIDERACIONES_2026.csv",
            "./SSD_NACIONAL_RECONSIDERACIONES_2026.csv"
        ];

        let rows = null;

        for (const ruta of rutas) {
            try {
                const resp = await fetch(ruta + "?t=" + Date.now(), { cache: "no-store" });
                if (!resp.ok) continue;

                const txt = await resp.text();
                if (!txt || txt.trim().length < 50) continue;
                if (/^\s*<!DOCTYPE/i.test(txt) || /<html/i.test(txt.slice(0, 300))) continue;

                const delim = detectarDelimitadorCSV(txt);
                const parsed = parseCSVApp(txt, delim);
                if (parsed.length > 0) {
                    rows = parsed;
                    console.log("[R2] Planilla cargada desde " + ruta + " (" + parsed.length + " filas)");
                    break;
                }
            } catch (e) {}
        }

        if (!rows || !rows.length) {
            const el = getEl("r2_desglose");
            if (el && (!data || !data.r2_reconsideraciones)) {
                el.innerHTML = `<span style="color:#c0392b;">No se pudo cargar <strong>SSD_RECONSIDERACIONES_RESPUESTAS_2026.csv</strong>.</span>`;
            }
            return;
        }

        const unique = new Set();
        const porRegion = {};
        const porTipo = {};
        let totalDARH = 0;
        let resueltosDARH = 0;
        let pendientesDARH = 0;

        for (const row of rows) {
            const tipoDoc = norm(row["TIPODOC"] || "");
            if (tipoDoc && !tipoDoc.includes("RECURSO DE RECONSIDERACION")) continue;

            const nProc = limpiar(row["NPROC"] || "");
            const nOP = limpiar(row["NOP"] || "");
            const region = limpiar(row["REGION"] || "Sin región");
            const key = `${norm(nProc)}|${norm(nOP)}|${norm(region)}`;

            if (nProc && unique.has(key)) continue;
            if (nProc) unique.add(key);

            if (!esDARHReconsideracion(row)) continue;

            totalDARH++;

            const tieneResp = norm(row["TIENERESPUESTA"] || "") === "SI" ||
                              Number(String(row["CANTIDADRESPUESTAS"] || "0").replace(/\D/g, "")) > 0;

            if (tieneResp) resueltosDARH++;
            else pendientesDARH++;

            if (!porRegion[region]) {
                porRegion[region] = { total: 0, resueltos: 0, pendientes: 0 };
            }
            porRegion[region].total++;
            if (tieneResp) porRegion[region].resueltos++;
            else porRegion[region].pendientes++;

            const codigos = limpiar(row["CODIGOSEXPEDIENTE"] || "");
            const asunto = limpiar(row["ASUNTO"] || "");
            const mCod = norm(codigos + " " + asunto).match(/\b(VPC|VP|VC|VT|ND|NR|PT|NI|VV|VF|VE|VD)\b/);
            const tipo = mCod ? mCod[1] : "OTRO_DARH";
            porTipo[tipo] = (porTipo[tipo] || 0) + 1;
        }

        setText("r2_total", fmtNum(totalDARH));
        setText("r2_resueltos", fmtNum(resueltosDARH));
        setText("r2_pendientes", fmtNum(pendientesDARH));

        const partesTipo = Object.entries(porTipo)
            .sort((a, b) => b[1] - a[1])
            .map(([t, n]) => `<strong>${t}:</strong> ${n}`)
            .join(" | ");

        const elDes = getEl("r2_desglose");
        if (elDes) {
            elDes.innerHTML = `
                <strong>Total Ingresos Reconsideración DARH 2026:</strong> ${fmtNum(totalDARH)} 
                &nbsp;|&nbsp; <strong>Resueltos / Con Respuesta:</strong> ${fmtNum(resueltosDARH)} 
                &nbsp;|&nbsp; <strong>Pendientes / Sin Respuesta:</strong> ${fmtNum(pendientesDARH)}<br>
                <span style="display:inline-block; margin-top:4px;"><strong>Por Código DARH:</strong> ${partesTipo || "Sin datos"}</span>
            `;
        }

        const tbodyReg = getEl("r2_tbody_regiones");
        if (tbodyReg) {
            const filas = Object.entries(porRegion)
                .sort((a, b) => b[1].total - a[1].total)
                .map(([reg, o]) => `
                    <tr>
                        <td style="text-align:left;">${reg}</td>
                        <td><strong>${o.total}</strong></td>
                        <td style="color:#27ae60; font-weight:600;">${o.resueltos}</td>
                        <td style="color:#f39c12; font-weight:600;">${o.pendientes}</td>
                    </tr>
                `).join("");

            tbodyReg.innerHTML = filas || `<tr><td colspan="4">Sin registros DARH</td></tr>`;
        }
    }

    /* ---------- helpers R8-R11 ---------- */
    function obtenerResueltosAnio(obj, anio, tipoKey) {
        if (obj && typeof obj === "object") {
            const a = String(anio);
            const vals = [
                obj["resueltos_" + a],
                obj["resueltos" + a],
                obj["resueltos_anio_" + a],
                obj.resueltos,
                obj.por_anio && obj.por_anio[a] ? obj.por_anio[a].resueltos : undefined,
                obj.por_anio && obj.por_anio[a] ? obj.por_anio[a].total : undefined,
                obj.porAnio && obj.porAnio[a] ? obj.porAnio[a].resueltos : undefined
            ];
            for (const v of vals) {
                if (v !== undefined && v !== null && !isNaN(Number(v)) && Number(v) > 0) {
                    return Number(v);
                }
            }
        }

        if (Number(anio) === 2026 && tipoKey && excel2026ByType && excel2026ByType[tipoKey]) {
            return excel2026ByType[tipoKey].resueltos_2026 || 0;
        }
        return 0;
    }

    function obtenerDesgloseAnio(obj, anio, tipoKey) {
        const a = String(anio);

        if (Number(anio) === 2026 && tipoKey && excel2026ByType && excel2026ByType[tipoKey]) {
            const ex = excel2026ByType[tipoKey].estados_2026;
            if (ex && Object.keys(ex).length > 0) return ex;
        }

        if (!obj || typeof obj !== "object") return null;

        const candidatos = [
            obj["estados_" + a],
            obj["estados" + a],
            obj["desglose_" + a],
            obj["desglose" + a],
            obj.estados_por_anio && obj.estados_por_anio[a],
            obj.estadosPorAnio && obj.estadosPorAnio[a],
            obj.por_anio && obj.por_anio[a] ? obj.por_anio[a].estados : undefined,
            obj.porAnio && obj.porAnio[a] ? obj.porAnio[a].estados : undefined
        ];

        for (const c of candidatos) {
            if (c && typeof c === "object" && !Array.isArray(c)) {
                const numericKeys = Object.keys(c).filter(k => typeof c[k] === "number");
                if (numericKeys.length > 0) return c;
            }
        }

        return null;
    }

    /* ---------- carga indicadores ---------- */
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
                if (!resp.ok) continue;

                const txt = await resp.text();
                if (!txt || !txt.trim()) continue;

                try {
                    const data = JSON.parse(txt);
                    console.log("[app.js] indicadores.json cargado desde " + ruta);
                    return data;
                } catch (e) {
                    console.error("[app.js] JSON inválido en " + ruta + ": " + e.message);
                }
            } catch (e) {}
        }

        return null;
    }

    /* ---------- carga general ---------- */
    async function cargarDatos() {
        const data = await obtenerIndicadores();
        const d = data || {};

        // 1) Cargar PT 2026
        try {
            await inicializarPT();
        } catch (e) {
            console.warn("[PT] Error:", e);
        }

        const generarDesgloseHTML = (estados, etiqueta) => {
            if (!estados || !Object.keys(estados).length) return "Sin desglose";
            const pref = etiqueta ? "<strong>Desglose " + etiqueta + ":</strong> " : "<strong>Desglose:</strong> ";
            return pref + Object.entries(estados).map(([k, v]) => k + ": " + v).join(" | ");
        };

        // 2) R1 con base + PT (también alinea R4)
        try {
            renderR1(d);
        } catch (e) {
            console.error("[R1] Error:", e);
        }

        // 3) R2
        try {
            if (d.r2_reconsideraciones) {
                setText("r2_total", d.r2_reconsideraciones.total || 0);
                setText("r2_resueltos", d.r2_reconsideraciones.resueltos || 0);
                if (d.r2_reconsideraciones.pendientes !== undefined) {
                    setText("r2_pendientes", d.r2_reconsideraciones.pendientes || 0);
                }
            }
            await cargarReconsideracionesR2(d);
        } catch (e) {
            console.error("[R2] Error:", e);
        }

        // 4) R3 y R4
        try {
            if (!window.__R3_SSD_CALCULADO__) {
                setText("r3_informes", d.r3_informes || 0);
            }
            if (totalR1ConPT > 0) {
                setText("r4_resoluciones", fmtNum(totalR1ConPT));
            } else {
                setText("r4_resoluciones", d.r4_resoluciones || 0);
            }
        } catch (e) {
            console.error("[R3/R4] Error:", e);
        }

        // 5) R6 alineado con R1
        try {
            await inicializarR6(d);
        } catch (e) {
            console.error("[R6] Error:", e);
        }

        // 6) R8
        try {
            const vp = (d.r8_obras && d.r8_obras.VP) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            setText("r8_vp_res", fmtNum(obtenerResueltosAnio(vp, 2026, "VP")));
            setText("r8_vp_total", fmtNum(vp.total || 0));
            setText("r8_vp_pen", fmtNum(vp.pendientes || 0));
            const elVp = getEl("r8_vp_estados");
            if (elVp) {
                const desVp = obtenerDesgloseAnio(vp, 2026, "VP");
                elVp.innerHTML = desVp ? generarDesgloseHTML(desVp, "2026") : "Sin desglose 2026";
            }

            const vc = (d.r8_obras && d.r8_obras.VC) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            setText("r8_vc_res", fmtNum(obtenerResueltosAnio(vc, 2026, "VC")));
            setText("r8_vc_total", fmtNum(vc.total || 0));
            setText("r8_vc_pen", fmtNum(vc.pendientes || 0));
            const elVc = getEl("r8_vc_estados");
            if (elVc) {
                const desVc = obtenerDesgloseAnio(vc, 2026, "VC");
                elVc.innerHTML = desVc ? generarDesgloseHTML(desVc, "2026") : "Sin desglose 2026";
            }
        } catch (e) {
            console.error("[R8] Error:", e);
        }

        // 7) R9
        try {
            const dp = d.r9_dp || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            setText("r9_res", fmtNum(obtenerResueltosAnio(dp, 2026, "DP")));
            setText("r9_total", fmtNum(dp.total || 0));
            setText("r9_pen", fmtNum(dp.pendientes || 0));
            const el = getEl("r9_estados");
            if (el) {
                const des = obtenerDesgloseAnio(dp, 2026, "DP");
                el.innerHTML = des ? generarDesgloseHTML(des, "2026") : "Sin desglose 2026";
            }
        } catch (e) {
            console.error("[R9] Error:", e);
        }

        // 8) R11
        try {
            const vt = (d.r11_traslados && d.r11_traslados.VT) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            setText("r11_vt_res", fmtNum(obtenerResueltosAnio(vt, 2026, "VT")));
            setText("r11_vt_total", fmtNum(vt.total || 0));
            setText("r11_vt_pen", fmtNum(vt.pendientes || 0));
            const elVt = getEl("r11_vt_estados");
            if (elVt) {
                const desVt = obtenerDesgloseAnio(vt, 2026, "VT");
                elVt.innerHTML = desVt ? generarDesgloseHTML(desVt, "2026") : "Sin desglose 2026";
            }

            const vpc = (d.r11_traslados && d.r11_traslados.VPC) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            setText("r11_vpc_res", fmtNum(obtenerResueltosAnio(vpc, 2026, "VPC")));
            setText("r11_vpc_total", fmtNum(vpc.total || 0));
            setText("r11_vpc_pen", fmtNum(vpc.pendientes || 0));
            const elVpc = getEl("r11_vpc_estados");
            if (elVpc) {
                const desVpc = obtenerDesgloseAnio(vpc, 2026, "VPC");
                elVpc.innerHTML = desVpc ? generarDesgloseHTML(desVpc, "2026") : "Sin desglose 2026";
            }
        } catch (e) {
            console.error("[R11] Error:", e);
        }
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", cargarDatos);
    } else {
        cargarDatos();
    }

})();
