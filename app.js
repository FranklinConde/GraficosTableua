'use strict';

let miGrafico = null;
let panel = null;
window.selectedChartFilter = null;

// --- NUEVO: CONTEXTO PARA GUARDAR DATOS DEL FILTRO ---
window.chartContext = {
    mapFechas: {},
    mapCats: {},
    settings: {},
    isRadial: false
};

// --- NUEVO: TERMINAL DE DIAGNÓSTICO ---
function logInfo(msg) {
    return; // <-- BORRAR ESTA PALABRA SI QUIERES VOLVER A VER LA TERMINAL NEGRA
    let term = document.getElementById('mi-terminal');
    if (!term) {
        term = document.createElement('div');
        term.id = 'mi-terminal';
        term.style.position = 'fixed';
        term.style.bottom = '5px';
        term.style.right = '5px';
        term.style.width = '280px';
        term.style.maxHeight = '150px';
        term.style.overflowY = 'auto';
        term.style.backgroundColor = 'rgba(0,0,0,0.9)';
        term.style.color = '#00FF00';
        term.style.fontSize = '11px';
        term.style.fontFamily = 'monospace';
        term.style.padding = '10px';
        term.style.zIndex = '999999';
        term.style.pointerEvents = 'none';
        term.style.borderRadius = '8px';
        term.style.border = '1px solid #333';
        document.body.appendChild(term);
    }
    let d = new Date();
    let time = d.getHours().toString().padStart(2, '0') + ':' + d.getMinutes().toString().padStart(2, '0') + ':' + d.getSeconds().toString().padStart(2, '0');
    term.innerHTML += `<div style="margin-bottom:4px; border-bottom: 1px solid #222; padding-bottom: 2px;">[${time}] ${msg}</div>`;
    term.scrollTop = term.scrollHeight;
}

// --- NUEVO: LIMPIEZA DE CAMPOS (Ej. MY(Fecha) -> Fecha) ---
function getCleanFieldName(fieldName) {
    if (!fieldName) return fieldName;
    const match = fieldName.match(/^[a-zA-Z_]+\((.+)\)$/);
    return match ? match[1] : fieldName;
}

// FUNCIONES UTILERÍA - MANTENIDAS 100%
function lightenColor(hex, lum) {
    hex = String(hex).replace(/[^0-9a-f]/gi, '');
    if (hex.length < 6) hex = hex[0] + hex[0] + hex[1] + hex[1] + hex[2] + hex[2];
    lum = lum || 0;
    let rgb = "#", c, i;
    for (i = 0; i < 3; i++) {
        c = parseInt(hex.substr(i * 2, 2), 16);
        c = Math.round(Math.min(Math.max(0, c + (c * lum)), 255)).toString(16);
        rgb += ("00" + c).substr(c.length);
    }
    return rgb;
}

function formatSmartDate(val, active) {
    if (!active || !val) return val;
    let s = val.toString().trim();
    const cleanNumeric = s.replace(/[,.]/g, '');
    if (cleanNumeric.length === 6 && !isNaN(cleanNumeric)) {
        const year = cleanNumeric.substring(2, 4);
        const monthNum = parseInt(cleanNumeric.substring(4, 6));
        const meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];
        if (monthNum >= 1 && monthNum <= 12) return meses[monthNum - 1] + "-" + year;
    }
    const parts = s.split(' ');
    if (parts.length === 2) {
        const monthPart = parts[0].toLowerCase();
        const yearPart = parts[1];
        if (yearPart.length === 4 && !isNaN(yearPart)) {
            const shortYear = yearPart.substring(2, 4);
            const dict = { 'january': 'Ene', 'february': 'Feb', 'march': 'Mar', 'april': 'Abr', 'may': 'May', 'june': 'Jun', 'july': 'Jul', 'august': 'Ago', 'september': 'Sep', 'october': 'Oct', 'november': 'Nov', 'december': 'Dic', 'enero': 'Ene', 'febrero': 'Feb', 'marzo': 'Mar', 'abril': 'Abr', 'mayo': 'May', 'junio': 'Jun', 'julio': 'Jul', 'agosto': 'Ago', 'septiembre': 'Sep', 'octubre': 'Oct', 'noviembre': 'Nov', 'diciembre': 'Dic' };
            if (dict[monthPart]) return dict[monthPart] + "-" + shortYear;
        }
    }
    return val;
}

function formatCustomValue(value, isPercent, decimals) {
    if (value === null || value === undefined || isNaN(value)) return '';
    let valFloat = parseFloat(value); let d = parseInt(decimals); if (isNaN(d) || d < 0) d = 0; if (d > 20) d = 20;
    let formattedString = new Intl.NumberFormat('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }).format(valFloat);
    return isPercent ? formattedString + '%' : formattedString;
}

async function renderApp() {
    try {
        const worksheet = tableau.extensions.worksheetContent.worksheet;
        const dataTable = await worksheet.getSummaryDataAsync();

        // CORRECCIÓN: Evitamos que la pantalla se quede colgada en "Cargando..."
        if (!dataTable || !dataTable.data || dataTable.data.length === 0) {
            if (panel) {
                panel.style.display = 'block';
                panel.innerHTML = '<div style="padding:20px; color:#666;">Sin datos. Agrega métricas a Detalles o ajusta los filtros en Tableau.</div>';
            }
            return;
        }
        if (panel) panel.style.display = 'none';

        const settings = tableau.extensions.settings.getAll();
        const chartType = settings.chartType || 'bar';

        // --- IDENTIFICACIÓN DE TIPO DE GRÁFICO ---
        const isPie = (chartType === 'pie');
        const isFunnel = (chartType === 'funnel'); // ¡NUEVO GRÁFICO!
        const esRadialBase = (isPie || isFunnel); // Agrupa gráficos que no usan ejes X/Y

        const esHoriz = settings.esHorizontal === 'true';
        const esStack = settings.esStack === 'true';
        const includeZero = settings.includeZero !== 'false';

        const esDegradado = settings.esDegradadoGlobal === 'true';
        const labelSize = parseInt(settings.labelFontSizeGlobal || settings.labelFontSize || 12);
        const mostrarLabelsPie = settings.mostrarLabelsPie !== 'false';
        const esPorcentaje = settings.formatoNumerico === 'porcentaje';
        const numDecimales = parseInt(settings.cantidadDecimales || 0);
        const lblRotate = isNaN(parseInt(settings.labelRotate)) ? 0 : parseInt(settings.labelRotate);
        const lblDistance = isNaN(parseInt(settings.labelDistance)) ? 15 : parseInt(settings.labelDistance);
        const lblAlign = settings.labelAlign || 'center';

        const idxFecha = dataTable.columns.findIndex(c => c.fieldName === settings.campoFecha);
        const idxCat = dataTable.columns.findIndex(c => c.fieldName === settings.campoCategoria);
        const idxPrincipal = dataTable.columns.findIndex(c => c.fieldName === settings.medidaPrincipal);
        const idxComp = dataTable.columns.findIndex(c => c.fieldName === settings.medidaComparativa);

        let secundarias = [];
        dataTable.columns.forEach((col, i) => {
            if (i !== idxFecha && i !== idxCat && i !== idxPrincipal && i !== idxComp && (col.dataType === 'float' || col.dataType === 'int')) {
                secundarias.push({ index: i, name: col.fieldName });
            }
        });

        let fechasSet = new Set(), categoriasSet = new Set(), agrupados = [];
        let mapFechas = {}, mapCats = {}; // AGREGADO PARA GUARDAR EL TEXTO DEL FILTRO

        dataTable.data.forEach(fila => {
            // CORRECCIÓN: Guardamos el TEXTO real (ej. November 2025) para enviarlo al filtro
            const rawF_formatted = fila[idxFecha]?.formattedValue || "---";
            const f = formatSmartDate(rawF_formatted, settings.formatoFechaSmart === 'true');
            mapFechas[f] = rawF_formatted;

            let c = "Total";
            if (idxCat !== -1) c = fila[idxCat]?.formattedValue || fila[idxCat]?.value?.toString() || "Total";
            mapCats[c] = c;

            fechasSet.add(f); categoriasSet.add(c);
            agrupados.push({
                f, c,
                vP: fila[idxPrincipal]?.value || 0,
                vC: idxComp !== -1 ? (fila[idxComp]?.value || 0) : null,
                vS: secundarias.map(m => fila[m.index]?.value || 0)
            });
        });

        // GUARDAMOS EN CONTEXTO GLOBAL PARA CUANDO SE HAGA CLIC
        window.chartContext.mapFechas = mapFechas;
        window.chartContext.mapCats = mapCats;
        window.chartContext.settings = settings;
        window.chartContext.isRadial = esRadialBase;

        const fechasEje = Array.from(fechasSet), catsEje = Array.from(categoriasSet);
        let series = [], valueAxes = [], categoryAxis = null;

        // --- LECTURA AUTOMÁTICA DE PALETA DESDE EL TEMA.JSON ---
        const paletaECharts = window.temaColores || ['#5470c6', '#91cc75', '#fac858', '#ee6666', '#73c0de', '#3ba272', '#fc8452', '#9a60b4', '#ea7ccc'];

        // --- LÓGICA PARA PIE O FUNNEL (Agrupan por Categoría) ---
        if (esRadialBase) {

            const dataAgregada = catsEje.map((cat, idx) => {
                const total = agrupados.filter(d => d.c === cat).reduce((sum, curr) => sum + curr.vP, 0);
                const colBase = settings['catColor_' + cat] || paletaECharts[idx % paletaECharts.length];

                // Degradado radial para Pie, Degradado Lineal (Arriba-Abajo) para Funnel
                let colorAplicado = colBase;
                if (esDegradado) {
                    if (isPie) {
                        colorAplicado = new echarts.graphic.RadialGradient(0.5, 0.5, 0.7, [{ offset: 0, color: lightenColor(colBase, 0.4) }, { offset: 1, color: colBase }]);
                    } else if (isFunnel) {
                        colorAplicado = new echarts.graphic.LinearGradient(0, 0, 0, 1, [{ offset: 0, color: lightenColor(colBase, 0.4) }, { offset: 1, color: colBase }]);
                    }
                }

                return {
                    name: cat,
                    value: total,
                    itemStyle: { color: colorAplicado }
                };
            });

            if (isPie) {
                const esModerno = (settings.esPieModerno === 'true');
                let pieLabel = {}, pieEmphasis = {}, pieLabelLine = {};

                if (esModerno) {
                    pieLabel = { show: false, position: 'center' };
                    pieEmphasis = { label: { show: true, fontSize: labelSize + 15, fontWeight: 'bold', formatter: (p) => `${p.name}\n${formatCustomValue(p.value, esPorcentaje, numDecimales)}` }, itemStyle: { shadowBlur: 10, shadowColor: 'rgba(0,0,0,0.5)' } };
                    pieLabelLine = { show: false };
                } else {
                    const pos = settings.labelPosition || 'outside';
                    const esAfuera = (pos === 'outside');
                    pieLabel = {
                        show: mostrarLabelsPie, position: pos, alignTo: esAfuera ? 'labelLine' : 'none', rotate: lblRotate,
                        formatter: esAfuera ? (p) => `{name|${p.name}}\n{val|${formatCustomValue(p.value, esPorcentaje, numDecimales)}}` : (p) => `${p.name}: ${formatCustomValue(p.value, esPorcentaje, numDecimales)}`,
                        rich: esAfuera ? { name: { fontSize: labelSize, color: settings.labelColor || '#FFFFFF', padding: [0, 0, 5, 0] }, val: { fontSize: labelSize - 2, color: '#aaaaaa' } } : undefined
                    };
                    pieLabelLine = { show: mostrarLabelsPie && esAfuera, length: 15, length2: 20 };
                    pieEmphasis = { itemStyle: { shadowBlur: 10, shadowColor: 'rgba(0,0,0,0.5)' } };
                }

                series.push({
                    name: 'Distribución', type: 'pie',
                    radius: [(settings.pieInner || "40") + "%", (settings.pieOuter || "70") + "%"],
                    avoidLabelOverlap: !esModerno,
                    itemStyle: esModerno ? { borderRadius: 10, borderColor: '#fff', borderWidth: 2 } : {},
                    label: pieLabel, labelLine: pieLabelLine, emphasis: pieEmphasis,
                    roseType: settings.esRosa === 'true' ? 'area' : undefined,
                    data: dataAgregada
                });
            }
            else if (isFunnel) {
                // --- CONSTRUCCIÓN DEL FUNNEL (EMBUDO) ---
                series.push({
                    name: 'Embudo',
                    type: 'funnel',
                    left: '10%', top: 60, bottom: 60, width: '80%',
                    sort: settings.funnelSort || 'descending',
                    gap: parseInt(settings.funnelGap || 2),
                    label: {
                        show: true,
                        position: settings.labelPosition || 'inside', // Soporta inside, right, left, etc.
                        fontSize: labelSize,
                        color: settings.labelColor || '#FFFFFF',
                        rotate: lblRotate, formatter: (p) => `${p.name}: ${formatCustomValue(p.value, esPorcentaje, numDecimales)}`
                    },
                    labelLine: { length: 10, lineStyle: { width: 1, type: 'solid' } },
                    itemStyle: { borderColor: '#fff', borderWidth: 1 },
                    emphasis: { label: { fontSize: labelSize + 5, fontWeight: 'bold' } },
                    data: dataAgregada
                });
            }

        } else {
            // --- LÓGICA CARTESIANA (Barras y Líneas) ---
            valueAxes.push({ show: settings.ocultarEjeY !== 'true', type: 'value', name: (settings.nombreEjeY || settings.medidaPrincipal), position: esHoriz ? 'top' : 'left', scale: !includeZero, axisLabel: { formatter: (v) => v >= 1000000 ? (v / 1000000) + 'M' : v } });
            secundarias.forEach((m, i) => { if (i < 2 && settings.syncAxes !== 'true') { const colL = settings['lineColor_' + m.name] || '#b6d634'; valueAxes.push({ show: settings.ocultarEjeY !== 'true', type: 'value', name: settings['lineName_' + m.name] || m.name, position: esHoriz ? 'bottom' : 'right', offset: i === 1 ? 60 : 0, scale: !includeZero, axisLine: { show: true, lineStyle: { color: colL } } }); } });
            categoryAxis = { show: settings.ocultarEjeX !== 'true', type: 'category', data: fechasEje, boundaryGap: chartType === 'bar' ? true : (settings.boundaryGap !== 'true'), axisLabel: { interval: 0, rotate: esHoriz ? 0 : 25, color: settings.xAxisLabelColor || '#666666', fontSize: parseInt(settings.xAxisLabelFontSize || 11) } };

            const crearSerieBase = (name, data, color, stackGroup) => {
                let s = {
                    name, type: chartType, stack: esStack ? stackGroup : undefined,
                    label: { show: true, fontSize: labelSize, color: settings.labelColor || '#FFFFFF', position: settings.labelPosition || 'inside', rotate: lblRotate, align: lblAlign, formatter: (p) => (p.value !== null && p.value !== undefined) ? formatCustomValue(p.value, esPorcentaje, numDecimales) : '' },
                    itemStyle: { color: esDegradado && chartType === 'bar' ? new echarts.graphic.LinearGradient(0, 0, 0, 1, [{ offset: 0, color: lightenColor(color, 0.4) }, { offset: 1, color: color }]) : color },
                    data
                };
                if (chartType === 'line') {
                    s.smooth = settings.esSuavizado === 'true'; s.symbol = settings.symbolShape || 'circle'; s.symbolSize = parseInt(settings.symbolSize || 10);
                    if (esDegradado) s.areaStyle = { color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [{ offset: 0, color: color }, { offset: 1, color: 'rgba(255,255,255,0)' }]), opacity: 0.3 };
                    if (settings.showMarkPoint === 'true') s.markPoint = { data: [{ type: 'max', name: 'Máx' }, { type: 'min', name: 'Mín' }] };
                    if (settings.showMarkLine === 'true') s.markLine = { data: [{ type: 'average', name: 'Prom' }] };
                } else { s.showBackground = settings.mostrarFondo === 'true'; }
                return s;
            };
            catsEje.forEach((cat, idx) => {
                const colBase = settings['catColor_' + cat] || paletaECharts[idx % paletaECharts.length];
                series.push(crearSerieBase(cat, fechasEje.map(f => agrupados.find(d => d.f === f && d.c === cat)?.vP || 0), colBase, 'stack1'));
                if (idxComp !== -1) {
                    const colC = settings['catColor_' + settings.medidaComparativa] || '#2ca02c';
                    series.push(crearSerieBase(`${cat} (Comp)`, fechasEje.map(f => agrupados.find(d => d.f === f && d.c === cat)?.vC || 0), colC, esStack ? 'stack1' : 'stack2'));
                }
            });
            secundarias.forEach((m, i) => { if (i < 2) { const colL = settings['lineColor_' + m.name] || '#b6d634'; series.push({ name: settings['lineName_' + m.name] || m.name, type: 'line', yAxisIndex: (esHoriz || settings.syncAxes === 'true') ? 0 : i + 1, itemStyle: { color: colL }, symbol: settings['lineSymbol_' + m.name] || 'emptyCircle', symbolSize: parseInt(settings.symbolSize || 10), label: { show: true, fontSize: parseInt(settings['lineLabelFontSize_' + m.name] || labelSize), color: settings['lineLabelColor_' + m.name] || settings.labelColor || '#FFFFFF', position: settings['lineLabelPosition_' + m.name] || 'top', align: settings['lineLabelAlign_' + m.name] || 'center', rotate: parseInt(settings['lineLabelRotate_' + m.name] || lblRotate), formatter: (p) => (p.value !== null && p.value !== undefined) ? formatCustomValue(p.value, esPorcentaje, numDecimales) : '' }, areaStyle: (settings['lineArea_' + m.name] === 'true') ? { color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [{ offset: 0, color: colL }, { offset: 1, color: 'rgba(255,255,255,0)' }]), opacity: 0.2 } : undefined, data: fechasEje.map(f => agrupados.filter(d => d.f === f).reduce((acc, curr) => acc + curr.vS[i], 0)) }); } });
        }

        const legendPos = settings.legendPosition || 'top';
        const isLegendScroll = settings.legendScroll === 'true';
        let configLeyenda = { type: isLegendScroll ? 'scroll' : 'plain', orient: (legendPos === 'left' || legendPos === 'right') ? 'vertical' : 'horizontal' };
        let paddingGrid = { top: 50, left: 10, right: secundarias.length > 0 ? 70 : 30, bottom: 5, containLabel: true };

        if (legendPos === 'top') { configLeyenda.top = 0; configLeyenda.left = 'center'; }
        else if (legendPos === 'bottom') { configLeyenda.bottom = 0; configLeyenda.left = 'center'; paddingGrid.bottom = 40; }
        else if (legendPos === 'left') { configLeyenda.left = 0; configLeyenda.top = 'middle'; paddingGrid.left = 90; }
        else if (legendPos === 'right') { configLeyenda.right = 0; configLeyenda.top = 'middle'; paddingGrid.right = paddingGrid.right + 90; }

        if (miGrafico) {
            miGrafico.clear();
            miGrafico.setOption({
                animationDuration: 2500, tooltip: { trigger: esRadialBase ? 'item' : 'axis', formatter: (params) => { if (Array.isArray(params)) { let res = params[0].name + '<br/>'; params.forEach(item => { res += `${item.marker} ${item.seriesName}: <b>${formatCustomValue(item.value, esPorcentaje, numDecimales)}</b><br/>`; }); return res; } return `${params.marker} ${params.name}<br/><b>${formatCustomValue(params.value, esPorcentaje, numDecimales)}</b>`; } },
                legend: configLeyenda, grid: esRadialBase ? undefined : paddingGrid,
                xAxis: !esRadialBase ? (esHoriz ? valueAxes : categoryAxis) : { show: false }, yAxis: !esRadialBase ? (esHoriz ? categoryAxis : valueAxes) : { show: false },
                dataZoom: esRadialBase ? undefined : [{ type: 'inside', orient: esHoriz ? 'vertical' : 'horizontal' }], series,
                toolbox: settings.mostrarToolbox === 'true' ? { show: true, feature: { dataView: { readOnly: true }, restore: {}, saveAsImage: {} } } : undefined
            }, true);
            setTimeout(() => miGrafico.resize(), 150);

            // --- TU LÓGICA DE ZOOM ORIGINAL + MI LÓGICA DE FILTRADO ---
            miGrafico.off('click');
            miGrafico.on('click', async (p) => {
                // 1. TU ZOOM INTACTO
                if (!esRadialBase) {
                    const start = Math.max(p.dataIndex - 2, 0);
                    const end = Math.min(p.dataIndex + 2, fechasEje.length - 1);
                    miGrafico.dispatchAction({ type: 'dataZoom', startValue: fechasEje[start], endValue: fechasEje[end] });
                }

                // 2. MI FILTRO HACIA TABLEAU
                try {
                    logInfo(`Clic en -> ${p.name} | Serie: ${p.seriesName || 'Total'}`);
                    const ctx = window.chartContext;
                    const sett = ctx.settings;
                    let filters = [];

                    if (ctx.isRadial) {
                        if (sett.campoCategoria && ctx.mapCats[p.name] !== undefined && p.name !== "Total") filters.push({ field: sett.campoCategoria, val: ctx.mapCats[p.name] });
                        else if (sett.campoFecha && ctx.mapFechas[p.name] !== undefined) filters.push({ field: sett.campoFecha, val: ctx.mapFechas[p.name] });
                    } else {
                        if (sett.campoFecha && ctx.mapFechas[p.name] !== undefined) filters.push({ field: sett.campoFecha, val: ctx.mapFechas[p.name] });
                        let sName = p.seriesName ? p.seriesName.replace(' (Comp)', '') : '';
                        if (sett.campoCategoria && ctx.mapCats[sName] !== undefined && sName !== "Total") filters.push({ field: sett.campoCategoria, val: ctx.mapCats[sName] });
                    }

                    if (filters.length > 0) {
                        const clickId = filters.map(f => f.val).join('_');
                        const ws = tableau.extensions.worksheetContent.worksheet;

                        if (window.selectedChartFilter === clickId) {
                            logInfo("Desactivando filtro...");
                            for (const f of filters) {
                                const clean = getCleanFieldName(f.field);
                                await ws.clearFilterAsync(f.field).catch(() => ws.clearFilterAsync(clean).catch(() => { }));
                            }
                            window.selectedChartFilter = null;
                        } else {
                            logInfo("Aplicando filtro en Tableau...");
                            for (const f of filters) {
                                const clean = getCleanFieldName(f.field);
                                await ws.applyFilterAsync(f.field, [f.val], 'replace').catch(() => {
                                    ws.applyFilterAsync(clean, [f.val], 'replace').catch(() => { });
                                });
                            }
                            window.selectedChartFilter = clickId;
                            logInfo(`Éxito. Filtrado por: ${filters.map(f => f.val).join(', ')}`);
                        }
                    }
                } catch (e) { logInfo("Error filtro: " + e.message); }
            });

            miGrafico.off('dblclick'); miGrafico.on('dblclick', () => { if (!esRadialBase) miGrafico.dispatchAction({ type: 'dataZoom', start: 0, end: 100 }); });
        }
    } catch (err) { logInfo("Error CRÍTICO: " + err.message); console.error(err); }
}

window.addEventListener('load', () => {
    panel = document.getElementById('panel-mensajes'); document.documentElement.style.cssText = 'margin:0;padding:0;height:100%;'; document.body.style.cssText = 'margin:0;padding:0;height:100%;overflow:hidden;background:transparent;';
    const contenedor = document.getElementById('grafico-container'); contenedor.style.cssText = 'position:absolute;top:0;left:0;width:100vw;height:100vh;margin:0;padding:0;';
    (function wait() {
        if (typeof tableau === 'undefined' || typeof echarts === 'undefined') { setTimeout(wait, 100); return; }
        tableau.extensions.initializeAsync({ 'configure': () => tableau.extensions.ui.displayDialogAsync(`${window.location.origin}/configure.html`, '', { height: 600, width: 450 }) }).then(async () => {

            // FUNCIÓN PARA DESTRUIR Y RECONSTRUIR EL TEMA SIN RECARGAR
            const arrancarTema = async (temaName) => {
                if (miGrafico) {
                    window.removeEventListener('resize', miGrafico.resize);
                    miGrafico.dispose();
                }
                try {
                    const r = await fetch(temaName + '.json');
                    const j = await r.json();
                    let cp = j.color || (j.theme && j.theme.color);
                    if (cp && Array.isArray(cp)) window.temaColores = cp;

                    if (j.themeName && j.theme) {
                        echarts.registerTheme(j.themeName, j.theme);
                        miGrafico = echarts.init(contenedor, j.themeName);
                    } else {
                        echarts.registerTheme(temaName, j);
                        miGrafico = echarts.init(contenedor, temaName);
                    }
                } catch (e) {
                    miGrafico = echarts.init(contenedor);
                    logInfo(`⚠️ Archivo ${temaName}.json no hallado -> Diseño normal.`);
                }

                window.addEventListener('resize', () => miGrafico.resize());

                // REASIGNAR CLIC DE FONDO TRAS DESTRUIR GRÁFICO
                miGrafico.getZr().on('click', async (event) => {
                    if (!event.target && window.selectedChartFilter) {
                        try {
                            const ws = tableau.extensions.worksheetContent.worksheet;
                            const ctx = window.chartContext;
                            if (ctx.settings.campoCategoria) await ws.clearFilterAsync(ctx.settings.campoCategoria).catch(() => ws.clearFilterAsync(getCleanFieldName(ctx.settings.campoCategoria)));
                            if (ctx.settings.campoFecha) await ws.clearFilterAsync(ctx.settings.campoFecha).catch(() => ws.clearFilterAsync(getCleanFieldName(ctx.settings.campoFecha)));
                            window.selectedChartFilter = null;
                            logInfo("Filtros limpiados desde el fondo.");
                        } catch (e) { }
                    }
                });
            };

            window.currentTheme = tableau.extensions.settings.getAll().nombreTema || 'tema';
            await arrancarTema(window.currentTheme);
            logInfo("Iniciando con lector de temas activo...");
            renderApp();

            // ESCUCHADOR DE CAMBIOS DE CONFIGURACIÓN SIN RECARGAR PÁGINA
            tableau.extensions.settings.addEventListener(tableau.TableauEventType.SettingsChanged, async () => {
                const nS = tableau.extensions.settings.getAll().nombreTema || 'tema';
                if (nS !== window.currentTheme) {
                    window.currentTheme = nS;
                    await arrancarTema(nS);
                }
                renderApp();
            });

            tableau.extensions.worksheetContent.worksheet.addEventListener(tableau.TableauEventType.SummaryDataChanged, renderApp);
        });
    })();
});