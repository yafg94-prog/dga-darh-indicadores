/* =========================================================
   Dashboard Sábana S2 (Data Lake DARH) - app.js
   R4 corregido: todas las resoluciones 2026 con número y fecha
   + desglose por estado y región
   R5: cruce Solicitudes ↔ Certificados 2026 por nombre normalizado
   ========================================================= */
(function () {
    "use strict";

    let chartR6Anio = null;
    let chartR6Tipo = null;
    let chartR5 = null;

    let r6Records = [];
    let r6Mode = "none";
    let r6AggPorAnio = {};
    let r6AggPorTipo = {};
    let r6AggPorRegion = {};

    let excel2026ByType = {};
    let r6ExcelCodesSet = new Set();

    // R4: resoluciones únicas 2026
    let r4ResMap = new Map();
    let r4ResolucionesCount = 0;

    // PT
    let ptData2026 = { total: 0, porRegion: {}, porEstado: {} };
    let ptAllByCode = new Map();

    // R1 base
    let r1Base = { meta: 9550, c1: 0, c2: 0, c3: 0, c4: 0, porRegion: {} };
    let totalR1ConPT = 0;

    const RE_NO_RESUELTO = /PENDIENTE|EN\s+TRAMITE|TRAMITACION|ASIGNAD|RECIBID|INGRESAD|EN\s+PROCESO|ABIERT|SIN\s+RESOL|EN\s+REVISION|OBSERVAD|SUBSAN|EN\s+ANALISIS|EN\s+ESTUDIO|POR\s+RESOLVER|EN\s+ESPERA|EN\s+COLA|PARALIZAD|SUSPENDID|NO\s+RESUELT|EN\s+CURSO|EN\s+EVALUACION|ELIMINAD/;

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
        if (/ELIMINAD/.test(e)) return null;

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

    /* ---------- R4: clasificación estado resolución ---------- */
    function clasificarEstadoResolucionR4(txt) {
        const e = norm(txt);
        if (!e) return "SIN ESTADO";

        if (/APROBAD|ACOGID|FAVORABLE|OTORGAD|CONCEDID|AUTORIZAD/.test(e)) return "APROBADA";
        if (/DENEGAD|RECHAZAD|DESFAVORABLE|INADMISIB|NEGAD|REBOLS/.test(e)) return "DENEGADA";
        if (/DESISTID|DESISTIMIENTO|ABANDON/.test(e)) return "DESISTIDA";
        if (/DELEGAD|DELEGACION|DELEGA/.test(e)) return "DELEGADA";

        if (/ARCHIVAD|ELIMINAD|CERRAD|TERMINAD|FINALIZAD|RESUELT|CONCLUID/.test(e)) return "OTRA";
        return "OTRA";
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

        const m = txt.match(/\b(19|20)\d{2}\b/);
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

    function numeroResolucionValido(v) {
        const s = limpiar(v);
        if (!s) return false;
        if (/^0+$/.test(s)) return false;
        if (/^[-—–]+$/.test(s)) return false;
        if (/^NO\s+TIENE$/i.test(s)) return false;
        return true;
    }

    /* ---------- regiones PT ---------- */
    function obtenerCodigoRegionPT(row, codigoExp) {
        const cod = norm(codigoExp || row["CODIGOEXPEDIENTE"] || row["CODIGO EXPEDIENTE"] || "");
        let m = cod.match(/^PT[-_]?(\d{2})/);
        if (m) {
            const num = Number(m[1]);
            if (num >= 1 && num <= 16) return String(num);
        }

        const reg = norm(row["REGION"] || row["REGIÓN"] || row["REGION_"] || "");
        const map = {
            "TARAPACA": "1", "ANTOFAGASTA": "2", "ATACAMA": "3", "COQUIMBO": "4",
            "VALPARAISO": "5", "OHIGGINS": "6", "O HIGGINS": "6", "MAULE": "7",
            "BIO BIO": "8", "BIOBIO": "8", "DE LA ARAUCANIA": "9", "ARAUCANIA": "9",
            "LOS LAGOS": "10", "AYSEN": "11", "MAGALLANES": "12", "METROPOLITANA": "13",
            "LOS RIOS": "14", "ARICA Y PARINACOTA": "15", "ARICA": "15",
            "NUBLE": "16", "ÑUBLE": "16"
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
            "TARAPACA": "1", "ANTOFAGASTA": "2", "ATACAMA": "3", "COQUIMBO": "4",
            "VALPARAISO": "5", "OHIGGINS": "6", "O HIGGINS": "6", "MAULE": "7",
            "BIO BIO": "8", "BIOBIO": "8", "DE LA ARAUCANIA": "9", "ARAUCANIA": "9",
            "LOS LAGOS": "10", "AYSEN": "11", "MAGALLANES": "12", "METROPOLITANA": "13",
            "LOS RIOS": "14", "ARICA Y PARINACOTA": "15", "ARICA": "15",
            "NUBLE": "16", "ÑUBLE": "16"
        };
        for (const k in map) {
            if (s.includes(k)) return map[k];
        }
        return null;
    }

    /* ---------- PT Excel ---------- */
    async function cargarFilasExcelPT() {
        if (!window.XLSX || !XLSX.read) return null;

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

                const ws = wb.Sheets["Reporte"] || wb.Sheets[wb.SheetNames[0]];
                if (!ws) continue;

                const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
                if (rows && rows.length) return rows;
            } catch (e) {}
        }
        return null;
    }

    function procesarPTExcel(rows) {
        ptData2026 = { total: 0, porRegion: {}, porEstado: {} };
        ptAllByCode = new Map();
        if (!rows || !rows.length) return;

        const headers = Object.keys(rows[0] || {});
        const findCol = (re) => headers.find(h => re.test(claveCol(h)));

        const cCod = findCol(/CODIGO.*EXPEDIENTE|CODIGOEXP/) || headers[1];
        const cEstado = findCol(/SITUACION.*ESTADO|ESTADO$/) || headers[15];
        const cFechaM = findCol(/FECHA.*APRUEBA|FECHA.*DENIEGA|FECHA.*DESISTE/) || headers[12];
        const cFechaO = findCol(/FECHA.*RECURSO/) || headers[14];
        const cIngreso = findCol(/FECHA.*INGRESO.*TRAMITE|FECHA.*INGRESO/) || headers[6];

        const unique2026 = new Set();
        const porRegion2026 = {};
        const porEstado2026 = { APROBADO: 0, DENEGADO: 0, DESISTIDO: 0 };

        for (const row of rows) {
            const estadoTxt = norm(row[cEstado] || "");
            let res = null;
            if (/APROBAD|ACOGID|FAVORABLE/.test(estadoTxt)) res = "APROBADO";
            else if (/DENEGAD|RECHAZAD|INADMISIB/.test(estadoTxt)) res = "DENEGADO";
            else if (/DESISTID/.test(estadoTxt)) res = "DESISTIDO";
            if (!res) continue;

            const codigoExp = limpiar(row[cCod] || "");
            const codNorm = norm(codigoExp) || ("SIN_COD_" + ptAllByCode.size);

            let anio = extraerAnioDeValor(row[cFechaM]);
            if (!anio) anio = extraerAnioDeValor(row[cFechaO]);
            if (!anio) anio = extraerAnioDeValor(row[cIngreso]);
            if (!anio) continue;

            const regCode = obtenerCodigoRegionPT(row, codigoExp);

            if (!ptAllByCode.has(codNorm)) {
                ptAllByCode.set(codNorm, {
                    codigoExp: codigoExp,
                    codigoNorm: codNorm,
                    anio: anio,
                    resultado: res,
                    regCode: regCode,
                    region: regCode !== "0" ? ("REGIÓN " + regCode) : "SIN REGIÓN"
                });
            }

            if (Number(anio) === 2026 && !unique2026.has(codNorm)) {
                unique2026.add(codNorm);
                porEstado2026[res] = (porEstado2026[res] || 0) + 1;
                porRegion2026[regCode] = (porRegion2026[regCode] || 0) + 1;
            }
        }

        ptData2026 = {
            total: unique2026.size,
            porRegion: porRegion2026,
            porEstado: porEstado2026
        };
    }

    async function inicializarPT() {
        const rows = await cargarFilasExcelPT();
        if (rows) procesarPTExcel(rows);
    }

    /* ---------- R1 ---------- */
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

        const tbody = getEl("tbody-regiones");
        const tfoot = getEl("tfoot-regiones");
        if (!tbody) return;

        const regionesSet = new Set([
            ...Object.keys(r1Base.porRegion || {}),
            ...Object.keys(ptData2026.porRegion || {})
        ]);

        const regionesOrdenadas = [...regionesSet].sort((a, b) => {
            const na = Number(a), nb = Number(b);
            if (!isNaN(na) && !isNaN(nb)) return na - nb;
            return String(a).localeCompare(String(b));
        });

        tbody.innerHTML = "";

        let sumT2Log = 0, sumT2Meta = 0, sumObLog = 0, sumObMeta = 0;
        let sumSsrLog = 0, sumSsrMeta = 0, sumVolLog = 0, sumVolMeta = 0;
        let sumPt = 0, sumTotLog = 0, sumTotMeta = 0;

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

    /* ---------- Excel datos_darh.xlsx ---------- */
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

                const wb = XLSX.read(buf, { type: "array", cellDates: true });
                if (!wb || !wb.SheetNames || !wb.SheetNames.length) continue;

                for (const nombreHoja of wb.SheetNames) {
                    const ws = wb.Sheets[nombreHoja];
                    if (!ws) continue;

                    const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
                    if (!rows || !rows.length) continue;

                    const hstr = Object.keys(rows[0]).map(claveCol).join("|");
                    if (/ESTADO|RESULTADO|SITUACION|DICTAMEN|FALLO|DECISION|RESOLUCION/.test(hstr)) {
                        return rows;
                    }
                }

                const ws0 = wb.Sheets[wb.SheetNames[0]];
                const rows0 = XLSX.utils.sheet_to_json(ws0, { defval: "" });
                if (rows0 && rows0.length) return rows0;
            } catch (e) {}
        }
        return null;
    }

    function initExcelBucket() {
        return { resueltos_2026: 0, estados_2026: {} };
    }

    function procesarFilasExcelR6(rows) {
        r6Records = [];
        r6ExcelCodesSet = new Set();
        r4ResMap = new Map();
        r4ResolucionesCount = 0;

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
        const colsFechaRes = findCols(/FECHA.*(RESOL|RESUEL|DICTAMEN|TERMINO|CIERRE|FIN|DOC)/);
        const colsFechaGen = findCols(/FECHA/);
        const colsTipo = findCols(/TIPO|CODIGO|COD|MATERIA|PROCESO|ASUNTO|CLASIFICACION|SUBTIPO|EXPEDIENTE/);
        const colsRegion = findCols(/REGION|ZONA|PROVINCIA|TERRITORIO/);
        const colsAnio = findCols(/^(ANO|ANIO|YEAR|PERIODO)$/);
        const colsUnidad = findCols(/UNIDAD.*RESOL|UNIDAD.*DOCUMENTO|UNIDAD RESOLUCION/);

        // Columnas de Número Resolución y Fecha Resolución (priorizar las correctas)
        const colsNumRes = findCols(/NUMERO.*(RES|R)|NRO.*(RES|R)|N.*RESOL|NUM.*RESOL|RESOLUCION.*(NUM|NRO)|NUMERORESOL|NUMEROR/);
        const colsFechaResM = findCols(/FECHA.*(RES|RESOL|DICTAMEN)|FECHARES|FECHARESOL/);

        let colL = null;
        if (colsNumRes.length > 0) colL = colsNumRes[0];
        else if (headers.length > 11) colL = headers[11]; // Respaldo: columna L "Número R"

        let colM = null;
        if (colsFechaResM.length > 0) colM = colsFechaResM[0];
        else if (headers.length > 12) colM = headers[12]; // Respaldo: columna M "Fecha Res"

        const colA = headers.length > 0 ? headers[0] : null;

        const uniqueByKey = new Map();

        for (let idx = 0; idx < rows.length; idx++) {
            const row = rows[idx];

            let region = "";
            for (const c of colsRegion) {
                const v = limpiar(row[c]);
                if (v) { region = v.toUpperCase(); break; }
            }
            if (!region) region = "SIN REGIÓN";
            else if (/^\d+$/.test(region)) region = "REGIÓN " + region;

            // Número resolución (priorizar columnas de resolución, no N° Doc)
            let numRawR4 = "";
            for (const c of colsNumRes) {
                const v = limpiar(row[c]);
                if (v) { numRawR4 = v; break; }
            }
            if (!numRawR4 && colL) numRawR4 = limpiar(row[colL]);

            // Fecha resolución (priorizar Fecha Res / Fecha Resolución)
            let fechaRawR4 = "";
            for (const c of colsFechaResM) {
                const v = limpiar(row[c]);
                if (v) { fechaRawR4 = v; break; }
            }
            if (!fechaRawR4 && colM) fechaRawR4 = limpiar(row[colM]);

            let anioRes = extraerAnioDeValor(fechaRawR4);
            if (!anioRes) {
                for (const c of colsFechaRes) { anioRes = extraerAnioDeValor(row[c]); if (anioRes) break; }
            }
            if (!anioRes) {
                for (const c of colsFechaGen) { anioRes = extraerAnioDeValor(row[c]); if (anioRes) break; }
            }

            const numKey = normalizarNumeroClave(numRawR4);
            const fechaKey = normalizarFechaClave(fechaRawR4);

            /* --- R4: todas las resoluciones únicas 2026 con número y fecha --- */
            if (Number(anioRes) === 2026 && numeroResolucionValido(numRawR4)) {
                let unidad = "";
                for (const c of colsUnidad) {
                    const v = limpiar(row[c]);
                    if (v) { unidad = v.toUpperCase(); break; }
                }

                let estadoRaw = "";
                for (const c of colsEstado) {
                    const v = limpiar(row[c]);
                    if (v) { estadoRaw = v; break; }
                }
                const estadoClasif = clasificarEstadoResolucionR4(estadoRaw);

                const keyRes = norm(unidad || region || "SIN UNIDAD") + "|" + numKey + "|" + (fechaKey || String(anioRes));

                if (!r4ResMap.has(keyRes)) {
                    r4ResMap.set(keyRes, {
                        region: region || "SIN REGIÓN",
                        estadoClasif: estadoClasif,
                        estadoRaw: estadoRaw,
                        num: numRawR4,
                        fecha: fechaRawR4
                    });
                } else {
                    const ex = r4ResMap.get(keyRes);
                    if (ex.estadoClasif === "OTRA" && estadoClasif !== "OTRA") {
                        ex.estadoClasif = estadoClasif;
                        ex.estadoRaw = estadoRaw;
                    }
                }
            }

            /* --- R6: solo expedientes resueltos --- */
            const estadoTxt = colsEstado.map(c => row[c]).join(" ");
            const resultado = clasificarEstadoResuelto(estadoTxt);
            if (!resultado) continue;

            let codigoExp = colA ? limpiar(row[colA]) : "";
            if (!codigoExp) {
                for (const c of colsCodigoExp) {
                    const v = limpiar(row[c]);
                    if (v) { codigoExp = v; break; }
                }
            }
            const codNorm = norm(codigoExp);

            let anio = anioRes;
            if (!anio) {
                for (const c of colsAnio) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            }
            if (!anio) {
                for (const c of colsFechaGen) { anio = extraerAnioDeValor(row[c]); if (anio) break; }
            }
            if (!anio) continue;

            let tipo = "OTROS";
            const mCod = codNorm.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|DP|VE|VD|SSR)\b/);
            if (mCod) {
                tipo = mCod[1];
            } else {
                const tipoTxt = norm(colsTipo.map(c => row[c]).join(" "));
                const mTipo = tipoTxt.match(/\b(VPC|VP|VC|VT|ND|NR|NV|VF|VV|NC|VFEI|PT|DP|VE|VD|SSR)\b/);
                if (mTipo) tipo = mTipo[1];
            }

            let key;
            if (codNorm && numKey && fechaKey) key = codNorm + "|" + numKey + "|" + fechaKey;
            else if (codNorm) key = "EXP|" + codNorm;
            else if (numKey && fechaKey) key = "RES|" + numKey + "|" + fechaKey;
            else key = "ROW|" + idx;

            if (!uniqueByKey.has(key)) {
                uniqueByKey.set(key, {
                    codigoNorm: codNorm,
                    anio: Number(anio),
                    tipo: tipo,
                    region: region,
                    resultado: resultado
                });
            } else {
                const ex = uniqueByKey.get(key);
                if (!ex.resultado && resultado) ex.resultado = resultado;
            }
        }

        r4ResolucionesCount = r4ResMap.size;

        for (const rec of uniqueByKey.values()) {
            if (!rec.resultado || !rec.anio) continue;
            r6Records.push({
                anio: rec.anio,
                tipo: rec.tipo,
                region: rec.region,
                resultado: rec.resultado
            });
            if (rec.codigoNorm) r6ExcelCodesSet.add(rec.codigoNorm);

            if (rec.anio === 2026) {
                let bucket = rec.tipo;
                if (bucket === "PT") bucket = "DP";
                if (!excel2026ByType[bucket]) bucket = "OTROS";
                excel2026ByType[bucket].resueltos_2026++;
                const lbl = etiquetaEstadoFemenina(rec.resultado);
                excel2026ByType[bucket].estados_2026[lbl] =
                    (excel2026ByType[bucket].estados_2026[lbl] || 0) + 1;
            }
        }
    }

    /* ---------- Render R4 ---------- */
    function renderR4() {
        const total = r4ResMap.size;

        let ap = 0, de = 0, ds = 0, del = 0, otras = 0;
        const porRegion = {};

        for (const item of r4ResMap.values()) {
            const reg = item.region || "SIN REGIÓN";
            if (!porRegion[reg]) {
                porRegion[reg] = { total: 0, aprobadas: 0, denegadas: 0, desistidas: 0, delegadas: 0, otras: 0 };
            }
            porRegion[reg].total++;

            const est = item.estadoClasif;
            if (est === "APROBADA") { ap++; porRegion[reg].aprobadas++; }
            else if (est === "DENEGADA") { de++; porRegion[reg].denegadas++; }
            else if (est === "DESISTIDA") { ds++; porRegion[reg].desistidas++; }
            else if (est === "DELEGADA") { del++; porRegion[reg].delegadas++; }
            else { otras++; porRegion[reg].otras++; }
        }

        setText("r4_resoluciones", fmtNum(total));
        setText("r4_aprobadas", fmtNum(ap));
        setText("r4_denegadas", fmtNum(de));
        setText("r4_desistidas", fmtNum(ds));
        setText("r4_delegadas", fmtNum(del));
        setText("r4_otras", fmtNum(otras));

        const elDes = getEl("r4_desglose_estados");
        if (elDes) {
            elDes.innerHTML = `
                <strong>Total Resoluciones Dictadas 2026:</strong> ${fmtNum(total)} 
                &nbsp;|&nbsp; <strong>Aprobadas:</strong> ${fmtNum(ap)} 
                &nbsp;|&nbsp; <strong>Denegadas:</strong> ${fmtNum(de)} 
                &nbsp;|&nbsp; <strong>Desistidas:</strong> ${fmtNum(ds)} 
                &nbsp;|&nbsp; <strong>Delegadas:</strong> ${fmtNum(del)} 
                &nbsp;|&nbsp; <strong>Otras / Sin Estado:</strong> ${fmtNum(otras)}
            `;
        }

        const tbody = getEl("r4_tbody_regiones");
        const tfoot = getEl("r4_tfoot_regiones");
        if (tbody) {
            const filas = Object.entries(porRegion)
                .sort((a, b) => b[1].total - a[1].total)
                .map(([reg, o]) => `
                    <tr>
                        <td style="text-align:left;">${reg}</td>
                        <td><strong>${o.total}</strong></td>
                        <td style="color:#27ae60; font-weight:600;">${o.aprobadas}</td>
                        <td style="color:#e74c3c; font-weight:600;">${o.denegadas}</td>
                        <td style="color:#f39c12; font-weight:600;">${o.desistidas}</td>
                        <td style="color:#3498db; font-weight:600;">${o.delegadas}</td>
                        <td style="color:#666; font-weight:600;">${o.otras}</td>
                    </tr>
                `).join("");

            tbody.innerHTML = filas || `<tr><td colspan="7">Sin resoluciones 2026</td></tr>`;
        }
        if (tfoot) {
            tfoot.innerHTML = `<tr>
                <td>TOTAL GENERAL</td>
                <td>${fmtNum(total)}</td>
                <td>${fmtNum(ap)}</td>
                <td>${fmtNum(de)}</td>
                <td>${fmtNum(ds)}</td>
                <td>${fmtNum(del)}</td>
                <td>${fmtNum(otras)}</td>
            </tr>`;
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
    }

    async function inicializarR6(data) {
        r6Records = [];
        r6ExcelCodesSet = new Set();
        r4ResMap = new Map();
        r4ResolucionesCount = 0;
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

    /* ---------- plugin suma por barra R6 ---------- */
    const r6TotalLabelsPlugin = {
        id: 'r6TotalLabels',
        afterDatasetsDraw(chart) {
            const { ctx, data } = chart;
            const n = data.labels ? data.labels.length : 0;
            if (!n) return;

            ctx.save();
            ctx.font = 'bold 10px Segoe UI';
            ctx.fillStyle = '#003366';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'bottom';

            let lastX = -999;
            let lastY = 999;

            for (let i = 0; i < n; i++) {
                let suma = 0;
                for (let di = 0; di < data.datasets.length; di++) {
                    suma += Number(data.datasets[di].data[i]) || 0;
                }
                if (suma <= 0) continue;

                const x = chart.scales.x.getPixelForValue(i);
                const yTop = chart.scales.y.getPixelForValue(suma);
                const texto = suma.toLocaleString('es-CL');

                if (n > 12 && Math.abs(x - lastX) < 28 && Math.abs(yTop - lastY) < 12) continue;

                ctx.fillText(texto, x, yTop - 4);
                lastX = x;
                lastY = yTop;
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

        const codFiltro = filtroRegion !== "TODAS" ? codigoRegionDesdeNombre(filtroRegion) : null;

        if (r6Mode === "records") {
            for (const rec of r6Records) {
                if (rec.anio < 2017 || rec.anio > 2026) continue;
                if (filtroRegion !== "TODAS" && rec.region !== filtroRegion) continue;

                if (!porAnio[rec.anio]) {
                    porAnio[rec.anio] = { aprobados: 0, denegados: 0, desistidos: 0, otros: 0, total: 0 };
                }
                const y = porAnio[rec.anio];
                y.total++;

                if (rec.resultado === "APROBADO") y.aprobados++;
                else if (rec.resultado === "DENEGADO") y.denegados++;
                else if (rec.resultado === "DESISTIDO") y.desistidos++;
                else y.otros++;

                porTipo[rec.tipo] = (porTipo[rec.tipo] || 0) + 1;
            }

            for (const pt of ptAllByCode.values()) {
                if (!pt.anio || pt.anio < 2017 || pt.anio > 2025) continue;
                if (!pt.resultado) continue;
                if (r6ExcelCodesSet.has(pt.codigoNorm)) continue;

                if (filtroRegion !== "TODAS") {
                    if (!codFiltro || pt.regCode !== codFiltro) continue;
                }

                if (!porAnio[pt.anio]) {
                    porAnio[pt.anio] = { aprobados: 0, denegados: 0, desistidos: 0, otros: 0, total: 0 };
                }
                const y = porAnio[pt.anio];
                y.total++;
                if (pt.resultado === "APROBADO") y.aprobados++;
                else if (pt.resultado === "DENEGADO") y.denegados++;
                else if (pt.resultado === "DESISTIDO") y.desistidos++;
                else y.otros++;

                porTipo["PT"] = (porTipo["PT"] || 0) + 1;
            }
        } else if (r6Mode === "agg") {
            Object.entries(r6AggPorAnio).forEach(([anio, v]) => {
                const ay = Number(anio);
                if (ay < 2017 || ay > 2026) return;
                if (filtroRegion !== "TODAS") return;
                porAnio[ay] = {
                    aprobados: v.aprobados,
                    denegados: v.denegados,
                    desistidos: v.desistidos,
                    otros: v.otros,
                    total: v.total
                };
            });
            Object.entries(r6AggPorTipo).forEach(([t, n]) => { porTipo[t] = n; });
        }

        const base2026Total = (r1Base.c1 + r1Base.c2 + r1Base.c3 + r1Base.c4) || 0;
        const ptTotal = ptData2026.total || 0;
        const targetGlobal2026 = totalR1ConPT || (base2026Total + ptTotal);

        if (filtroRegion === "TODAS" && targetGlobal2026 > 0) {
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

            ap += Number(ptData2026.porEstado.APROBADO) || 0;
            de += Number(ptData2026.porEstado.DENEGADO) || 0;
            ds += Number(ptData2026.porEstado.DESISTIDO) || 0;

            const total2026 = ap + de + ds + ot;
            porAnio[2026] = { aprobados: ap, denegados: de, desistidos: ds, otros: ot, total: total2026 };

            if (ptTotal > 0) porTipo["PT"] = (porTipo["PT"] || 0) + ptTotal;

            const nota = getEl("r6_nota_2026");
            if (nota) {
                nota.textContent = `Año 2026: ${fmtNum(targetGlobal2026)} expedientes resueltos (Base ${fmtNum(base2026Total)} + PT ${fmtNum(ptTotal)}) — alineado con R1. Años 2017-2025 calculados desde datos_darh.xlsx.`;
            }
        } else if (filtroRegion !== "TODAS") {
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
                    if (totEx > 0 && baseReg > 0) {
                        const f = baseReg / totEx;
                        ap = Math.round(ap * f);
                        de = Math.round(de * f);
                        ds = Math.round(ds * f);
                        ot = baseReg - ap - de - ds;
                        if (ot < 0) { ap += ot; ot = 0; }
                    } else {
                        ap = baseReg; de = 0; ds = 0; ot = 0;
                    }
                    ot += ptReg;
                    porAnio[2026] = { aprobados: ap, denegados: de, desistidos: ds, otros: ot, total: targetReg2026 };
                }
            }
            const nota = getEl("r6_nota_2026");
            if (nota) nota.textContent = `Filtro por región: ${filtroRegion}`;
        }

        const anios = Object.keys(porAnio)
            .map(n => Number(n))
            .filter(n => n >= 2017 && n <= 2026)
            .sort((a, b) => a - b);

        totalResueltos = 0; totalAp = 0; totalDe = 0; totalDs = 0; totalOtros = 0;
        anios.forEach(a => {
            const v = porAnio[a];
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
                        title: { display: true, text: "Resueltos por Año (suma indicada sobre cada barra)" },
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

    /* ---------- R2 ---------- */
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

        if ((esFiscalizacion || soloCodigosNoDARH) && !clasif.includes("RELACIONADO_DARH")) return false;
        if (clasif.includes("RELACIONADO_DARH")) return true;

        if (!clasif) {
            if (/DARH|ADMINISTRACION\s+(DE\s+|Y\s+)?RECURSOS\s+HIDRICOS/.test(destino + " " + origen + " " + evidencias)) return true;
            if (/\b(ND|NR|VP|VPC|VC|VT|PT)-\d/.test(codigos + " " + asunto)) return true;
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
                if (parsed.length > 0) { rows = parsed; break; }
            } catch (e) {}
        }
        if (!rows || !rows.length) return;

        const unique = new Set();
        const porRegion = {};
        const porTipo = {};
        let totalDARH = 0, resueltosDARH = 0, pendientesDARH = 0;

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
            if (tieneResp) resueltosDARH++; else pendientesDARH++;

            if (!porRegion[region]) porRegion[region] = { total: 0, resueltos: 0, pendientes: 0 };
            porRegion[region].total++;
            if (tieneResp) porRegion[region].resueltos++; else porRegion[region].pendientes++;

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

    /* ---------- R5: Reporte Solicitudes CPA (con cruce Certificados 2026) ---------- */

    function normNombreCruce(s) {
        if (!s) return "";
        let t = String(s)
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "")
            .toUpperCase();

        t = t.replace(/\b(Y\s+OTROS?|Y\s+OTRA)\b/g, " ");
        t = t.replace(/\bSOCIEDAD\s+ANONIMA\b/g, " ");
        t = t.replace(/\bS\.?\s*A\.?\b/g, " ");
        t = t.replace(/\bLTDA\.?\b/g, " ");
        t = t.replace(/\bLIMITADA\b/g, " ");
        t = t.replace(/\bS\.?\s*P\.?\s*A\.?\b/g, " ");
        t = t.replace(/\bE\.?\s*I\.?\s*R\.?\s*L\.?\b/g, " ");
        t = t.replace(/\bEIRL\b/g, " ");
        t = t.replace(/\bS\.?\s*A\.?\s*C\.?\b/g, " ");
        t = t.replace(/\bSAC\b/g, " ");
        t = t.replace(/\bEN\s+FORMACION\b/g, " ");

        t = t.replace(/[^A-Z0-9\s]/g, " ");
        t = t.replace(/\s+/g, " ").trim();
        return t;
    }

    async function cargarCSVApp(nombreArchivo) {
        const rutas = [
            nombreArchivo,
            "./" + nombreArchivo,
            "datos/" + nombreArchivo,
            "../" + nombreArchivo
        ];
        for (const ruta of rutas) {
            try {
                const resp = await fetch(ruta + "?t=" + Date.now(), { cache: "no-store" });
                if (!resp.ok) continue;
                const txt = await resp.text();
                if (!txt || txt.trim().length < 50) continue;
                if (/^\s*<!DOCTYPE/i.test(txt) || /<html/i.test(txt.slice(0, 300))) continue;
                const delim = detectarDelimitadorCSV(txt);
                const parsed = parseCSVApp(txt, delim);
                if (parsed.length > 0) return parsed;
            } catch (e) {}
        }
        return null;
    }

    async function cargarCertificados2026() {
        const data = await cargarCSVApp("DGA_Certificados_2026.csv");
        if (!data || !data.length) return { total: 0, certs: [], porNombre: new Map() };

        const certs = [];
        const porNombre = new Map();
        let id = 0;

        for (const row of data) {
            const anio = limpiar(obtenerProp(row, ["ANIODECERTIFICADO", "ANIO", "ANODECERTIFICADO"]));
            if (anio && !/2026/.test(anio)) continue;

            const nombre = limpiar(obtenerProp(row, ["NOMBREDEUSUARIOA", "NOMBRE", "NOMBREDEUSUARIO"]));
            const nn = normNombreCruce(nombre);
            const rut = limpiar(obtenerProp(row, ["RUT"]));
            const expediente = limpiar(obtenerProp(row, ["NROEXPEDIENTESOL", "NROEXPEDIENTE"]));
            const nroCert = limpiar(obtenerProp(row, ["NUMERODECERTIFICADO", "NUMEROCERTIFICADO"]));
            const estado = limpiar(obtenerProp(row, ["ESTADO"]));
            const procedencia = limpiar(obtenerProp(row, ["PROCEDENCIA"]));

            const cert = {
                id: id++,
                nombre, nombreNorm: nn, rut, expediente,
                nroCertificado: nroCert, estado, procedencia
            };
            certs.push(cert);
            if (nn) {
                if (!porNombre.has(nn)) porNombre.set(nn, []);
                porNombre.get(nn).push(cert);
            }
        }

        return { total: certs.length, certs, porNombre };
    }

    async function cargarSolicitudesCPA() {
        const data = await cargarCSVApp("DGA_Solicitudes.csv");
        if (!data || !data.length) {
            const elDes = getEl("r5_desglose");
            if (elDes) elDes.innerHTML = `<span style="color:#c0392b;">No se pudo cargar <strong>DGA_Solicitudes.csv</strong>.</span>`;
            return;
        }

        // Cargar certificados 2026 para cruce
        const certsData = await cargarCertificados2026();
        const totalCerts = certsData.total || 0;
        const certsPorNombre = certsData.porNombre || new Map();

        const headers = Object.keys(data[0] || {});
        const findCol = (re) => headers.find(h => re.test(claveCol(h)));

        const cEstado = findCol(/ESTADOSOLICITUD|ESTADO/) || headers[5];
        const cRegion = findCol(/REGION/) || headers[8];
        const cProcedencia = findCol(/PROCEDENCIA/) || headers[10];
        const cAnio = findCol(/ANIOSOLICITUD|ANOSOLICITUD|ANO/) || headers[1];
        const cNumero = findCol(/NUMEROSOLICITUD/) || headers[0];
        const cNombre = findCol(/NOMBRESOLICITANTE|NOMBRE/) || headers[4];

        const unique = new Set();
        let totalSol = 0;
        let egresosCruce = 0;
        let pendientesStock = 0;

        const porRegion = {};
        const porProcedencia = {};
        const porEstadoSol = {};
        const certsUsados = new Set();

        for (const row of data) {
            const anioTxt = limpiar(row[cAnio] || "");
            if (anioTxt && !/2026/.test(anioTxt)) continue;

            const nroSol = limpiar(row[cNumero] || "");
            const key = nroSol ? ("SOL|" + norm(nroSol)) : "";
            if (key && unique.has(key)) continue;
            if (key) unique.add(key);

            const nombre = limpiar(row[cNombre] || "");
            const nn = normNombreCruce(nombre);
            const certsMatch = certsPorNombre.get(nn) || [];
            const tieneCert = certsMatch.length > 0;

            const region = limpiar(row[cRegion] || "Sin Región");
            const procedencia = limpiar(row[cProcedencia] || "Sin Procedencia");
            const estadoTxt = row[cEstado] || "Sin Estado";

            totalSol++;
            porEstadoSol[limpiar(estadoTxt)] = (porEstadoSol[limpiar(estadoTxt)] || 0) + 1;

            if (!porRegion[region]) porRegion[region] = { total: 0, egresos: 0, pendientes: 0 };
            porRegion[region].total++;

            if (!porProcedencia[procedencia]) porProcedencia[procedencia] = { total: 0, egresos: 0, pendientes: 0 };
            porProcedencia[procedencia].total++;

            if (tieneCert) {
                egresosCruce++;
                porRegion[region].egresos++;
                porProcedencia[procedencia].egresos++;
                for (const cert of certsMatch) certsUsados.add(cert.id);
            } else {
                pendientesStock++;
                porRegion[region].pendientes++;
                porProcedencia[procedencia].pendientes++;
            }
        }

        const certsHuerfanos = totalCerts - certsUsados.size;
        const pctCruce = totalSol > 0 ? ((egresosCruce / totalSol) * 100).toFixed(1) : "0.0";

        // Cards
        setText("r5_ingresos", fmtNum(totalSol));
        setText("r5_egresos", fmtNum(egresosCruce));
        setText("r5_pendientes", fmtNum(pendientesStock));
        setText("r5_certs_total", fmtNum(totalCerts));
        setText("r5_certs_huerfanos", fmtNum(certsHuerfanos));

        // Desglose
        const elDes = getEl("r5_desglose");
        if (elDes) {
            const partesEstado = Object.entries(porEstadoSol)
                .sort((a, b) => b[1] - a[1])
                .slice(0, 5)
                .map(([k, v]) => `<strong>${k}:</strong> ${v}`)
                .join(" | ");

            elDes.innerHTML = `
                <strong>Total Solicitudes CPA 2026:</strong> ${fmtNum(totalSol)} 
                &nbsp;|&nbsp; <strong>Egresos (cruce):</strong> ${fmtNum(egresosCruce)} 
                &nbsp;|&nbsp; <strong>Pendientes Stock:</strong> ${fmtNum(pendientesStock)} 
                &nbsp;|&nbsp; <strong>% Cruce:</strong> ${pctCruce}%<br>
                <strong>Total Certificados 2026:</strong> ${fmtNum(totalCerts)} 
                &nbsp;|&nbsp; <strong>Cruzados:</strong> ${fmtNum(certsUsados.size)} 
                &nbsp;|&nbsp; <strong>Huérfanos:</strong> ${fmtNum(certsHuerfanos)}<br>
                <span style="display:inline-block; margin-top:4px;"><strong>Estados planilla solicitud:</strong> ${partesEstado || "Sin datos"}</span>
                <span style="display:inline-block; margin-top:4px; color:#666; font-size:11px;"><em>Egresos y Pendientes se calculan por cruce de nombre normalizado (no por estado en planilla).</em></span>
            `;
        }

        // Tabla procedencia
        const tbodyProc = getEl("r5_tbody_procedencia");
        if (tbodyProc) {
            const filas = Object.entries(porProcedencia)
                .sort((a, b) => b[1].total - a[1].total)
                .map(([proc, o]) => `
                    <tr>
                        <td style="text-align:left;">${proc}</td>
                        <td><strong>${o.total}</strong></td>
                        <td style="color:#27ae60; font-weight:600;">${o.egresos}</td>
                        <td style="color:#f39c12; font-weight:600;">${o.pendientes}</td>
                    </tr>
                `).join("");
            tbodyProc.innerHTML = filas || `<tr><td colspan="4">Sin registros</td></tr>`;
        }

        // Tabla región
        const tbodyReg = getEl("r5_tbody_regiones");
        const tfootReg = getEl("r5_tfoot_regiones");
        if (tbodyReg) {
            const filas = Object.entries(porRegion)
                .sort((a, b) => b[1].total - a[1].total)
                .map(([reg, o]) => {
                    const pct = o.total > 0 ? ((o.egresos / o.total) * 100).toFixed(1) + "%" : "0%";
                    return `
                        <tr>
                            <td style="text-align:left;">${reg}</td>
                            <td><strong>${o.total}</strong></td>
                            <td style="color:#27ae60; font-weight:600;">${o.egresos}</td>
                            <td style="color:#f39c12; font-weight:600;">${o.pendientes}</td>
                            <td>${pct}</td>
                        </tr>`;
                }).join("");
            tbodyReg.innerHTML = filas || `<tr><td colspan="5">Sin registros</td></tr>`;
        }
        if (tfootReg) {
            tfootReg.innerHTML = `<tr>
                <td>TOTAL GENERAL</td>
                <td>${fmtNum(totalSol)}</td>
                <td>${fmtNum(egresosCruce)}</td>
                <td>${fmtNum(pendientesStock)}</td>
                <td>${pctCruce}%</td>
            </tr>`;
        }

        // Gráfico
        const ctx = getEl("grafico_r5_estado");
        if (ctx && window.Chart) {
            if (chartR5) { try { chartR5.destroy(); } catch (e) {} chartR5 = null; }
            chartR5 = new Chart(ctx.getContext("2d"), {
                type: "doughnut",
                data: {
                    labels: ["Egresos (cruce)", "Pendientes Stock", "Cert. Huérfanos"],
                    datasets: [{
                        data: [egresosCruce, pendientesStock, certsHuerfanos],
                        backgroundColor: ["#27ae60", "#f39c12", "#95a5a6"]
                    }]
                },
                options: {
                    responsive: true,
                    plugins: {
                        title: { display: true, text: "Solicitudes CPA 2026 (por cruce con certificados)" },
                        legend: { position: "top" }
                    }
                }
            });
        }
    }

    /* ---------- Reconciliación desglose con total ---------- */
    function reconciliarDesglose(total, estados) {
        const out = {};
        let suma = 0;

        Object.entries(estados || {}).forEach(([k, v]) => {
            const n = Number(v) || 0;
            if (n > 0) {
                out[k] = (out[k] || 0) + n;
                suma += n;
            }
        });

        total = Number(total) || 0;
        if (suma < total) {
            const k = "Indeterminado / Sin Denominación";
            out[k] = (out[k] || 0) + (total - suma);
        } else if (suma > total && total >= 0) {
            const factor = total / suma;
            const out2 = {};
            let accum = 0;
            const keys = Object.keys(out);
            keys.forEach((k, idx) => {
                let val = idx === keys.length - 1 ? total - accum : Math.round(out[k] * factor);
                if (val < 0) val = 0;
                out2[k] = val;
                accum += val;
            });
            return out2;
        }
        return out;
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
                try { return JSON.parse(txt); } catch (e) {}
            } catch (e) {}
        }
        return null;
    }

    /* ---------- carga general ---------- */
    async function cargarDatos() {
        const data = await obtenerIndicadores();
        const d = data || {};

        try { await inicializarPT(); } catch (e) { console.warn("[PT] Error:", e); }

        const generarDesgloseHTML = (estados, etiqueta) => {
            if (!estados || !Object.keys(estados).length) return "Sin desglose";
            const pref = etiqueta ? "<strong>Desglose " + etiqueta + ":</strong> " : "<strong>Desglose:</strong> ";
            return pref + Object.entries(estados).map(([k, v]) => k + ": " + v).join(" | ");
        };

        try { renderR1(d); } catch (e) { console.error("[R1] Error:", e); }

        try {
            if (d.r2_reconsideraciones) {
                setText("r2_total", d.r2_reconsideraciones.total || 0);
                setText("r2_resueltos", d.r2_reconsideraciones.resueltos || 0);
                if (d.r2_reconsideraciones.pendientes !== undefined) {
                    setText("r2_pendientes", d.r2_reconsideraciones.pendientes || 0);
                }
            }
            await cargarReconsideracionesR2(d);
        } catch (e) { console.error("[R2] Error:", e); }

        try { await inicializarR6(d); } catch (e) { console.error("[R6] Error:", e); }

        try {
            if (!window.__R3_SSD_CALCULADO__) setText("r3_informes", d.r3_informes || 0);
            renderR4();
        } catch (e) { console.error("[R3/R4] Error:", e); }

        try { await cargarSolicitudesCPA(); } catch (e) { console.error("[R5] Error:", e); }

        try {
            const vp = (d.r8_obras && d.r8_obras.VP) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            const vpEx = excel2026ByType.VP || { resueltos_2026: 0, estados_2026: {} };
            const vpTotal2026 = Number(vp.resueltos) > 0 ? Number(vp.resueltos) : (vpEx.resueltos_2026 || 0);
            const vpDesglose = reconciliarDesglose(vpTotal2026, vpEx.estados_2026);

            setText("r8_vp_res", fmtNum(vpTotal2026));
            setText("r8_vp_total", fmtNum(vp.total || 0));
            setText("r8_vp_pen", fmtNum(vp.pendientes || 0));
            const elVp = getEl("r8_vp_estados");
            if (elVp) elVp.innerHTML = vpTotal2026 > 0 ? generarDesgloseHTML(vpDesglose, "2026") : "Sin desglose 2026";

            const vc = (d.r8_obras && d.r8_obras.VC) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            const vcEx = excel2026ByType.VC || { resueltos_2026: 0, estados_2026: {} };
            const vcTotal2026 = Number(vc.resueltos) > 0 ? Number(vc.resueltos) : (vcEx.resueltos_2026 || 0);
            const vcDesglose = reconciliarDesglose(vcTotal2026, vcEx.estados_2026);

            setText("r8_vc_res", fmtNum(vcTotal2026));
            setText("r8_vc_total", fmtNum(vc.total || 0));
            setText("r8_vc_pen", fmtNum(vc.pendientes || 0));
            const elVc = getEl("r8_vc_estados");
            if (elVc) elVc.innerHTML = vcTotal2026 > 0 ? generarDesgloseHTML(vcDesglose, "2026") : "Sin desglose 2026";
        } catch (e) { console.error("[R8] Error:", e); }

        try {
            const dp = d.r9_dp || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            const dpEx = excel2026ByType.DP || { resueltos_2026: 0, estados_2026: {} };
            const baseDP = Number(dp.resueltos) > 0 ? Number(dp.resueltos) : (dpEx.resueltos_2026 || 0);
            const ptTotal = ptData2026.total || 0;
            const totalDP = baseDP + ptTotal;

            const estadosDP = { ...(dpEx.estados_2026 || {}) };
            if (ptTotal > 0) {
                if (ptData2026.porEstado.APROBADO) estadosDP["Aprobada"] = (estadosDP["Aprobada"] || 0) + ptData2026.porEstado.APROBADO;
                if (ptData2026.porEstado.DENEGADO) estadosDP["Denegada"] = (estadosDP["Denegada"] || 0) + ptData2026.porEstado.DENEGADO;
                if (ptData2026.porEstado.DESISTIDO) estadosDP["Desistida"] = (estadosDP["Desistida"] || 0) + ptData2026.porEstado.DESISTIDO;
            }
            const desDP = reconciliarDesglose(totalDP, estadosDP);

            setText("r9_res", fmtNum(totalDP));
            setText("r9_total", fmtNum(dp.total || 0));
            setText("r9_pen", fmtNum(dp.pendientes || 0));
            const el = getEl("r9_estados");
            if (el) el.innerHTML = totalDP > 0 ? generarDesgloseHTML(desDP, "2026") : "Sin desglose 2026";
        } catch (e) { console.error("[R9] Error:", e); }

        try {
            const vt = (d.r11_traslados && d.r11_traslados.VT) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            const vtEx = excel2026ByType.VT || { resueltos_2026: 0, estados_2026: {} };
            const vtTotal2026 = Number(vt.resueltos) > 0 ? Number(vt.resueltos) : (vtEx.resueltos_2026 || 0);
            const vtDesglose = reconciliarDesglose(vtTotal2026, vtEx.estados_2026);

            setText("r11_vt_res", fmtNum(vtTotal2026));
            setText("r11_vt_total", fmtNum(vt.total || 0));
            setText("r11_vt_pen", fmtNum(vt.pendientes || 0));
            const elVt = getEl("r11_vt_estados");
            if (elVt) elVt.innerHTML = vtTotal2026 > 0 ? generarDesgloseHTML(vtDesglose, "2026") : "Sin desglose 2026";

            const vpc = (d.r11_traslados && d.r11_traslados.VPC) || { total: 0, resueltos: 0, pendientes: 0, estados: {} };
            const vpcEx = excel2026ByType.VPC || { resueltos_2026: 0, estados_2026: {} };
            const vpcTotal2026 = Number(vpc.resueltos) > 0 ? Number(vpc.resueltos) : (vpcEx.resueltos_2026 || 0);
            const vpcDesglose = reconciliarDesglose(vpcTotal2026, vpcEx.estados_2026);

            setText("r11_vpc_res", fmtNum(vpcTotal2026));
            setText("r11_vpc_total", fmtNum(vpc.total || 0));
            setText("r11_vpc_pen", fmtNum(vpc.pendientes || 0));
            const elVpc = getEl("r11_vpc_estados");
            if (elVpc) elVpc.innerHTML = vpcTotal2026 > 0 ? generarDesgloseHTML(vpcDesglose, "2026") : "Sin desglose 2026";
        } catch (e) { console.error("[R11] Error:", e); }
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", cargarDatos);
    } else {
        cargarDatos();
    }
})();
