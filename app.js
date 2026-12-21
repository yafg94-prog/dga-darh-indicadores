/* =========================================================
   Dashboard Sábana S2 (Data Lake DARH) - app.js
   R6: expedientes únicos por Código de Expediente en todos los años
       + PT histórico sin duplicar + 2026 alineado con R1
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
    let r6ExcelCodesSet = new Set();

    let excel2026ByType = {};

    // PT (R1 usa 2026; R6 usa todos los años disponibles)
    let ptData2026 = { total: 0, porRegion: {}, porEstado: {} };
    let ptAllByCode = new Map(); // codigoNorm -> { codigoExp, anio, resultado, region }

    // R1 base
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

        const m = txt.match(/\b(19|20)\d{2}\b/);
        if (m) return Number(m[0]);

        const d = new Date(txt);
        if (!isNaN(d.getFullYear()) && d.getFullYear() >= 1900 && d.getFullYear() <= 2100) {
            return d.getFullYear();
        }
        return null;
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

    /* ---------- Carga PT (todos los años) ---------- */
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
                if (rows && rows.length) {
                    console.log("[PT] Planilla PT cargada desde " + ruta + " (" + rows.length + " filas)");
                    return rows;
                }
            } catch (e) {
                console.warn("[PT] No se pudo leer " + ruta + ":", e && e.message ? e.message : e);
            }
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

            // Guardar para R6 todos los años (único por código)
            if (!ptAllByCode.has(codNorm)) {
                ptAllByCode.set(codNorm, {
                    codigoExp: codigoExp,
                    codigoNorm: codNorm,
                    anio: anio,
                    resultado: res,
                    region: regCode !== "0" ? ("REGIÓN " + regCode) : "SIN REGIÓN"
                });
            }

            // Para R1 (solo 2026)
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
        console.log("[PT] 2026 resueltos:", ptData2026, "| PT histórico total códigos:", ptAllByCode.size);
    }

    async function inicializarPT() {
        const rows = await cargarFilasExcelPT();
        if (rows) procesarPTExcel(rows);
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

        // R4 alineado con R1
        setText("r4_resoluciones", fmtNum(totalR1ConPT));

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

    /* ---------- Excel datos_darh.xlsx para R6 ---------- */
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

        // Deduplicación por Código de Expediente (expediente único)
        const uniqueByExpediente = new Map();

        for (let idx = 0; idx < rows.length; idx++) {
            const row = rows[idx];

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

            const fechaResRaw = colM ? row[colM] : "";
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
            if (!anio) continue;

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

            const key = codNorm ? ("EXP|" + codNorm) : ("ROW|" + idx);

            if (!uniqueByExpediente.has(key)) {
                uniqueByExpediente.set(key, {
                    codigoExp: codigoExp,
                    codigoNorm: codNorm,
                    anio: anio,
                    tipo: tipo,
                    region: region,
                    resultado: resultado
                });
                if (codNorm) r6ExcelCodesSet.add(codNorm);
            } else {
                const ex = uniqueByExpediente.get(key);
                // Preferir resolución final (no intermedia) y año más reciente
                if (!ex.resultado && resultado) ex.resultado = resultado;
                if (anio > ex.anio) {
                    ex.anio = anio;
                    if (resultado) ex.resultado = resultado;
                }
            }
        }

        for (const rec of uniqueByExpediente.values()) {
            if (!rec.resultado || !rec.anio) continue;
            r6Records.push({
                anio: rec.anio,
                tipo: rec.tipo,
                region: rec.region,
                resultado: rec.resultado
            });

            if (Number(rec.anio) === 2026) {
                let bucket = rec.tipo;
                if (bucket === "PT") bucket = "DP";
                if (!excel2026ByType[bucket]) bucket = "OTROS";

                excel2026ByType[bucket].resueltos_2026++;
                const lbl = etiquetaEstadoFemenina(rec.resultado);
                excel2026ByType[bucket].estados_2026[lbl] =
                    (excel2026ByType[bucket].estados_2026[lbl] || 0) + 1;
            }
        }

        console.log("[R6] Expedientes únicos (por Código de Expediente) en Excel:", r6Records.length);
    }

    /* ---------- fallback JSON ---------- */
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

    /* ---------- Plugin suma por barra sin solapamiento ---------- */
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
                const barPx = chart.scales.y.getPixelForValue(0) - yTop;
                const texto = suma.toLocaleString('es-CL');

                // Evitar solapamiento en años muy pequeños/juntos
                if (barPx < 14 && suma < 300) continue;
                if (Math.abs(x - lastX) < 28 && Math.abs(yTop - lastY) < 12) continue;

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

        if (r6Mode === "records") {
            for (const rec of r6Records) {
                if (filtroRegion !== "TODAS" && rec.region !== filtroRegion) continue;

                if (!porAnio[rec.anio]) {
                    porAnio[rec.anio] = { aprobados: 0, denegados: 0, desistidos: 0, otros:
