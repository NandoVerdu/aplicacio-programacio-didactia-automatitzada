

function mostrarGanttEvaluacion() {
  const html = HtmlService.createHtmlOutputFromFile('gantt')
    .setWidth(1200)
    .setHeight(750);
  SpreadsheetApp.getUi().showModalDialog(html, 'Diagrama de Gantt de la Evaluación');
}

/**
 * Procesa los datos de las actividades para generar una estructura compatible con un diagrama de Gantt.
 * Calcula el rango de fechas (mínimo de inicio y máximo de fin) para cada RA y CE.
 */
function obtenerDatosParaGantt2() {
  try {
    // 1. Calcular las fechas de inicio y fin de CADA ACTIVIDAD (reutilizamos la lógica)
    // Usamos una versión simplificada de la lógica de distribución para obtener el mapa de fechas.
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaActividades = ss.getSheetByName('ACTIVIDADES');
    const hojaConfiguracion = ss.getSheetByName('CONFIGURACIÓN');
    const hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');
    if (!hojaActividades || hojaActividades.getLastRow() < 2) throw new Error('No hay datos en ACTIVIDADES.');

    const actividades = hojaActividades.getDataRange().getValues();
    const encabezados = actividades.shift();
    const idxCodigo = encabezados.indexOf("Código");
    const idxDuracion = encabezados.indexOf("Duración");
    const idxRA = encabezados.indexOf("Resultado Aprendizaje");
    const idxCE = encabezados.indexOf("Criterio Evaluación");
    if ([idxCodigo, idxDuracion, idxRA, idxCE].includes(-1)) throw new Error('Faltan columnas esenciales en ACTIVIDADES.');

    const festivos = hojaConfiguracion.getRange("B12:Z13").getValues().flat().filter(f => f instanceof Date);
    const fechaInicioCurso = hojaConfiguracion.getRange("B8").getValue();
    const horasPorDia = hojaConfiguracion.getRange("K2:O2").getValues()[0].map(h => parseFloat(String(h).replace(',', '.')) || 0);

    let actividadesOrdenadas = [];
    if (hojaTemp && hojaTemp.getLastRow() > 1) {
        const codigosOrdenados = hojaTemp.getRange(2, 2, hojaTemp.getLastRow() - 1, 1).getValues().flat().filter(Boolean);
        const mapaActividades = new Map(actividades.map(act => [act[idxCodigo], act]));
        codigosOrdenados.forEach(codigo => {
            const actividad = mapaActividades.get(codigo);
            if (actividad) actividadesOrdenadas.push(actividad);
        });
    }
    if (actividadesOrdenadas.length === 0) {
        const idxUnidad = encabezados.indexOf("Unidad Didáctica");
        actividadesOrdenadas = actividades.sort((a,b)=> a[idxUnidad] - b[idxUnidad]);
    }
    
    const fechasActividades = new Map();
    let semanaActual = new Date(fechaInicioCurso);
    semanaActual.setDate(semanaActual.getDate() - (semanaActual.getDay() === 0 ? 6 : semanaActual.getDay() - 1));
    let actividadIdx = 0;
    let horasRestantesActividad = 0;
    let actividadActual = null;
    while (actividadIdx < actividadesOrdenadas.length) {
        for (let i = 0; i < 5; i++) {
            const dia = new Date(semanaActual);
            dia.setDate(dia.getDate() + i);
            if (festivos.some(f => f.getTime() === dia.getTime()) || !horasPorDia[i]) continue;
            let horasDisponiblesHoy = horasPorDia[i];
            while (horasDisponiblesHoy > 0 && actividadIdx < actividadesOrdenadas.length) {
                if (!actividadActual || horasRestantesActividad <= 0) {
                    actividadActual = actividadesOrdenadas[actividadIdx];
                    const codigo = actividadActual[idxCodigo];
                    horasRestantesActividad = parseFloat(String(actividadActual[idxDuracion]).replace(',', '.')) || 0;
                    if (!fechasActividades.has(codigo)) fechasActividades.set(codigo, { start: dia, end: dia });
                }
                const codigo = actividadActual[idxCodigo];
                const horasAsignadas = Math.min(horasRestantesActividad, horasDisponiblesHoy);
                fechasActividades.get(codigo).end = dia; // Actualizamos la fecha de fin
                horasRestantesActividad -= horasAsignadas;
                horasDisponiblesHoy -= horasAsignadas;
                if (horasRestantesActividad <= 0.01) {
                    actividadIdx++;
                    actividadActual = null;
                }
            }
        }
        semanaActual.setDate(semanaActual.getDate() + 7);
    }
    
    // 2. Agrupar las fechas por RA y CE
    const rangosRA = new Map();
    const rangosCE = new Map();

    actividades.forEach(act => {
        const codigoActividad = act[idxCodigo];
        const fechas = fechasActividades.get(codigoActividad);
        if (!fechas) return;

        const ras = String(act[idxRA] || '').split(/\s*,\s*/).filter(Boolean);
        const ces = String(act[idxCE] || '').split(/\s*,\s*/).filter(Boolean);

        ras.forEach(ra => {
            if (!rangosRA.has(ra)) rangosRA.set(ra, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosRA.get(ra).start) rangosRA.get(ra).start = fechas.start;
                if (fechas.end > rangosRA.get(ra).end) rangosRA.get(ra).end = fechas.end;
            }
        });

        ces.forEach(ce => {
            if (!rangosCE.has(ce)) rangosCE.set(ce, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosCE.get(ce).start) rangosCE.get(ce).start = fechas.start;
                if (fechas.end > rangosCE.get(ce).end) rangosCE.get(ce).end = fechas.end;
            }
        });
    });

    // 3. Formatear los datos para la librería Frappe Gantt
    const formatearFecha = (fecha) => fecha.toISOString().split('T')[0];
    
    const ganttTasks = [];
    rangosRA.forEach((fechas, ra) => {
        ganttTasks.push({
            id: ra,
            name: ra,
            start: formatearFecha(fechas.start),
            end: formatearFecha(fechas.end),
            custom_class: 'bar-ra' // Clase CSS para darles color
        });
    });

    rangosCE.forEach((fechas, ce) => {
        ganttTasks.push({
            id: ce,
            name: ce,
            start: formatearFecha(fechas.start),
            end: formatearFecha(fechas.end),
            custom_class: 'bar-ce' // Clase CSS para darles color
        });
    });

    return { success: true, data: ganttTasks.sort((a,b) => a.name.localeCompare(b.name, undefined, {numeric: true})) };

  } catch (e) {
    Logger.log(e.toString());
    return { success: false, error: e.message };
  }
}

function obtenerDatosParaGantt3() {
  try {
    // 1. CÁLCULO DE FECHAS DE ACTIVIDADES (SIN CAMBIOS)
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaActividades = ss.getSheetByName('ACTIVIDADES');
    const hojaConfiguracion = ss.getSheetByName('CONFIGURACIÓN');
    const hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');
    if (!hojaActividades || hojaActividades.getLastRow() < 2) throw new Error('No hay datos en ACTIVIDADES.');
    const actividades = hojaActividades.getDataRange().getValues();
    const encabezados = actividades.shift();
    const idxCodigo = encabezados.indexOf("Código");
    const idxDuracion = encabezados.indexOf("Duración");
    const idxRA = encabezados.indexOf("Resultado Aprendizaje");
    const idxCE = encabezados.indexOf("Criterio Evaluación");
    if ([idxCodigo, idxDuracion, idxRA, idxCE].includes(-1)) throw new Error('Faltan columnas esenciales en ACTIVIDADES.');
    const festivos = hojaConfiguracion.getRange("B12:Z13").getValues().flat().filter(f => f instanceof Date);
    const fechaInicioCurso = hojaConfiguracion.getRange("B8").getValue();
    const horasPorDia = hojaConfiguracion.getRange("K2:O2").getValues()[0].map(h => parseFloat(String(h).replace(',', '.')) || 0);
    let actividadesOrdenadas = [];
    if (hojaTemp && hojaTemp.getLastRow() > 1) {
        const codigosOrdenados = hojaTemp.getRange(2, 2, hojaTemp.getLastRow() - 1, 1).getValues().flat().filter(Boolean);
        const mapaActividades = new Map(actividades.map(act => [act[idxCodigo], act]));
        codigosOrdenados.forEach(codigo => {
            const actividad = mapaActividades.get(codigo);
            if (actividad) actividadesOrdenadas.push(actividad);
        });
    }
    if (actividadesOrdenadas.length === 0) {
        const idxUnidad = encabezados.indexOf("Unidad Didáctica");
        actividadesOrdenadas = actividades.sort((a,b)=> a[idxUnidad] - b[idxUnidad]);
    }
    const fechasActividades = new Map();
    let semanaActual = new Date(fechaInicioCurso);
    semanaActual.setDate(semanaActual.getDate() - (semanaActual.getDay() === 0 ? 6 : semanaActual.getDay() - 1));
    let actividadIdx = 0;
    let horasRestantesActividad = 0;
    let actividadActual = null;
    while (actividadIdx < actividadesOrdenadas.length) {
        for (let i = 0; i < 5; i++) {
            const dia = new Date(semanaActual);
            dia.setDate(dia.getDate() + i);
            if (festivos.some(f => f.getTime() === dia.getTime()) || !horasPorDia[i]) continue;
            let horasDisponiblesHoy = horasPorDia[i];
            while (horasDisponiblesHoy > 0 && actividadIdx < actividadesOrdenadas.length) {
                if (!actividadActual || horasRestantesActividad <= 0) {
                    actividadActual = actividadesOrdenadas[actividadIdx];
                    const codigo = actividadActual[idxCodigo];
                    horasRestantesActividad = parseFloat(String(actividadActual[idxDuracion]).replace(',', '.')) || 0;
                    if (!fechasActividades.has(codigo)) fechasActividades.set(codigo, { start: dia, end: dia });
                }
                const codigo = actividadActual[idxCodigo];
                fechasActividades.get(codigo).end = dia;
                const horasAsignadas = Math.min(horasRestantesActividad, horasDisponiblesHoy);
                horasRestantesActividad -= horasAsignadas;
                horasDisponiblesHoy -= horasAsignadas;
                if (horasRestantesActividad <= 0.01) {
                    actividadIdx++;
                    actividadActual = null;
                }
            }
        }
        semanaActual.setDate(semanaActual.getDate() + 7);
    }
    
    // 2. AGRUPACIÓN DE FECHAS POR RA Y CE (SIN CAMBIOS)
    const rangosRA = new Map();
    const rangosCE = new Map();
    actividades.forEach(act => {
        const codigoActividad = act[idxCodigo];
        const fechas = fechasActividades.get(codigoActividad);
        if (!fechas) return;
        const ras = String(act[idxRA] || '').split(/\s*,\s*/).filter(Boolean);
        const ces = String(act[idxCE] || '').split(/\s*,\s*/).filter(Boolean);
        ras.forEach(ra => {
            if (!rangosRA.has(ra)) rangosRA.set(ra, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosRA.get(ra).start) rangosRA.get(ra).start = fechas.start;
                if (fechas.end > rangosRA.get(ra).end) rangosRA.get(ra).end = fechas.end;
            }
        });
        ces.forEach(ce => {
            if (!rangosCE.has(ce)) rangosCE.set(ce, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosCE.get(ce).start) rangosCE.get(ce).start = fechas.start;
                if (fechas.end > rangosCE.get(ce).end) rangosCE.get(ce).end = fechas.end;
            }
        });
    });

    // 3. FORMATEO DE DATOS PARA FRAPPE GANTT (SIN CAMBIOS)
    const formatearFecha = (fecha) => fecha.toISOString().split('T')[0];
    const ganttTasks = [];
    rangosRA.forEach((fechas, ra) => {
        ganttTasks.push({ id: ra, name: ra, start: formatearFecha(fechas.start), end: formatearFecha(fechas.end), custom_class: 'bar-ra' });
    });
    rangosCE.forEach((fechas, ce) => {
        ganttTasks.push({ id: ce, name: ce, start: formatearFecha(fechas.start), end: formatearFecha(fechas.end), custom_class: 'bar-ce' });
    });

    // === 4. ORDENACIÓN INTELIGENTE (LA CORRECCIÓN CLAVE) ===
    ganttTasks.sort((a, b) => {
      // Función para extraer [módulo, tipo, identificador] de un código
      const parseCode = (code) => {
        const match = code.match(/^([A-Z0-9]+)_(RA|CE)_?(\d+[A-Z]?)/i);
        if (!match) return [code, '', '']; // Fallback
        return [match[1], match[2], match[3]]; // [Módulo, Tipo, Identificador]
      };
      
      const [moduloA, tipoA, idA] = parseCode(a.name);
      const [moduloB, tipoB, idB] = parseCode(b.name);
      
      // 1. Ordenar por módulo
      if (moduloA < moduloB) return -1;
      if (moduloA > moduloB) return 1;
      
      // 2. Si el módulo es el mismo, ordenar por tipo (CEs antes que RAs)
      if (tipoA < tipoB) return -1;
      if (tipoA > tipoB) return 1;
      
      // 3. Si el tipo es el mismo, ordenar numéricamente por identificador
      return idA.localeCompare(idB, undefined, { numeric: true });
    });

    return { success: true, data: ganttTasks };

  } catch (e) {
    Logger.log(e.toString());
    return { success: false, error: e.message };
  }
}

// REEMPLAZA ESTA FUNCIÓN EN TU ARCHIVO .GS

/**
 * Procesa los datos para generar una estructura compatible con un diagrama de Gantt.
 * VERSIÓN MEJORADA: Elimina el prefijo del módulo del nombre para mayor claridad.
 */
function obtenerDatosParaGantt4() {
  try {
    // 1. CÁLCULO DE FECHAS DE ACTIVIDADES (SIN CAMBIOS)
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaActividades = ss.getSheetByName('ACTIVIDADES');
    const hojaConfiguracion = ss.getSheetByName('CONFIGURACIÓN');
    const hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');
    if (!hojaActividades || hojaActividades.getLastRow() < 2) throw new Error('No hay datos en ACTIVIDADES.');
    const actividades = hojaActividades.getDataRange().getValues();
    const encabezados = actividades.shift();
    const idxCodigo = encabezados.indexOf("Código");
    const idxDuracion = encabezados.indexOf("Duración");
    const idxRA = encabezados.indexOf("Resultado Aprendizaje");
    const idxCE = encabezados.indexOf("Criterio Evaluación");
    if ([idxCodigo, idxDuracion, idxRA, idxCE].includes(-1)) throw new Error('Faltan columnas esenciales en ACTIVIDADES.');
    const festivos = hojaConfiguracion.getRange("B12:Z13").getValues().flat().filter(f => f instanceof Date);
    const fechaInicioCurso = hojaConfiguracion.getRange("B8").getValue();
    const horasPorDia = hojaConfiguracion.getRange("K2:O2").getValues()[0].map(h => parseFloat(String(h).replace(',', '.')) || 0);
    let actividadesOrdenadas = [];
    if (hojaTemp && hojaTemp.getLastRow() > 1) {
        const codigosOrdenados = hojaTemp.getRange(2, 2, hojaTemp.getLastRow() - 1, 1).getValues().flat().filter(Boolean);
        const mapaActividades = new Map(actividades.map(act => [act[idxCodigo], act]));
        codigosOrdenados.forEach(codigo => {
            const actividad = mapaActividades.get(codigo);
            if (actividad) actividadesOrdenadas.push(actividad);
        });
    }
    if (actividadesOrdenadas.length === 0) {
        const idxUnidad = encabezados.indexOf("Unidad Didáctica");
        actividadesOrdenadas = actividades.sort((a,b)=> a[idxUnidad] - b[idxUnidad]);
    }
    const fechasActividades = new Map();
    let semanaActual = new Date(fechaInicioCurso);
    semanaActual.setDate(semanaActual.getDate() - (semanaActual.getDay() === 0 ? 6 : semanaActual.getDay() - 1));
    let actividadIdx = 0;
    let horasRestantesActividad = 0;
    let actividadActual = null;
    while (actividadIdx < actividadesOrdenadas.length) {
        for (let i = 0; i < 5; i++) {
            const dia = new Date(semanaActual);
            dia.setDate(dia.getDate() + i);
            if (festivos.some(f => f.getTime() === dia.getTime()) || !horasPorDia[i]) continue;
            let horasDisponiblesHoy = horasPorDia[i];
            while (horasDisponiblesHoy > 0 && actividadIdx < actividadesOrdenadas.length) {
                if (!actividadActual || horasRestantesActividad <= 0) {
                    actividadActual = actividadesOrdenadas[actividadIdx];
                    const codigo = actividadActual[idxCodigo];
                    horasRestantesActividad = parseFloat(String(actividadActual[idxDuracion]).replace(',', '.')) || 0;
                    if (!fechasActividades.has(codigo)) fechasActividades.set(codigo, { start: dia, end: dia });
                }
                const codigo = actividadActual[idxCodigo];
                fechasActividades.get(codigo).end = dia;
                const horasAsignadas = Math.min(horasRestantesActividad, horasDisponiblesHoy);
                horasRestantesActividad -= horasAsignadas;
                horasDisponiblesHoy -= horasAsignadas;
                if (horasRestantesActividad <= 0.01) {
                    actividadIdx++;
                    actividadActual = null;
                }
            }
        }
        semanaActual.setDate(semanaActual.getDate() + 7);
    }
    
    // 2. AGRUPACIÓN DE FECHAS POR RA Y CE (SIN CAMBIOS)
    const rangosRA = new Map();
    const rangosCE = new Map();
    actividades.forEach(act => {
        const codigoActividad = act[idxCodigo];
        const fechas = fechasActividades.get(codigoActividad);
        if (!fechas) return;
        const ras = String(act[idxRA] || '').split(/\s*,\s*/).filter(Boolean);
        const ces = String(act[idxCE] || '').split(/\s*,\s*/).filter(Boolean);
        ras.forEach(ra => {
            if (!rangosRA.has(ra)) rangosRA.set(ra, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosRA.get(ra).start) rangosRA.get(ra).start = fechas.start;
                if (fechas.end > rangosRA.get(ra).end) rangosRA.get(ra).end = fechas.end;
            }
        });
        ces.forEach(ce => {
            if (!rangosCE.has(ce)) rangosCE.set(ce, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosCE.get(ce).start) rangosCE.get(ce).start = fechas.start;
                if (fechas.end > rangosCE.get(ce).end) rangosCE.get(ce).end = fechas.end;
            }
        });
    });

    // 3. FORMATEO DE DATOS PARA FRAPPE GANTT (MODIFICADO)
    const formatearFecha = (fecha) => fecha.toISOString().split('T')[0];
    const ganttTasks = [];
    
    // Función para limpiar el prefijo
    const limpiarPrefijo = (codigo) => {
        const indiceGuion = codigo.indexOf('_');
        return indiceGuion !== -1 ? codigo.substring(indiceGuion + 1) : codigo;
    };

    rangosRA.forEach((fechas, ra) => {
        ganttTasks.push({
            id: ra, // El ID completo se mantiene para la lógica de filtrado
            name: limpiarPrefijo(ra), // El nombre a mostrar viene sin prefijo
            start: formatearFecha(fechas.start),
            end: formatearFecha(fechas.end),
            custom_class: 'bar-ra'
        });
    });

    rangosCE.forEach((fechas, ce) => {
        ganttTasks.push({
            id: ce, // El ID completo se mantiene
            name: limpiarPrefijo(ce), // El nombre a mostrar viene sin prefijo
            start: formatearFecha(fechas.start),
            end: formatearFecha(fechas.end),
            custom_class: 'bar-ce'
        });
    });

    // 4. ORDENACIÓN INTELIGENTE (Ahora usa el ID completo para ordenar)
    ganttTasks.sort((a, b) => {
      const parseCode = (code) => {
        const match = code.match(/^([A-Z0-9]+)_(RA|CE)_?(\d+[A-Z]?)/i);
        if (!match) return [code, '', ''];
        return [match[1], match[2], match[3]];
      };
      
      // Ordenamos usando el 'id' que contiene el código completo
      const [moduloA, tipoA, idA] = parseCode(a.id);
      const [moduloB, tipoB, idB] = parseCode(b.id);
      
      if (moduloA < moduloB) return -1;
      if (moduloA > moduloB) return 1;
      if (tipoA < tipoB) return -1;
      if (tipoA > tipoB) return 1;
      return idA.localeCompare(idB, undefined, { numeric: true });
    });

    return { success: true, data: ganttTasks };

  } catch (e) {
    Logger.log(e.toString());
    return { success: false, error: e.message };
  }
}

// REEMPLAZA ESTA FUNCIÓN EN TU ARCHIVO .GS

/**
 * Procesa los datos para generar una estructura compatible con un diagrama de Gantt.
 * VERSIÓN MEJORADA: Añade las descripciones de RAs y CEs para mostrarlas en el tooltip.
 */
function obtenerDatosParaGantt() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaActividades = ss.getSheetByName('ACTIVIDADES');
    const hojaConfiguracion = ss.getSheetByName('CONFIGURACIÓN');
    const hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');
    const hojaResultados = ss.getSheetByName('RESULTADOS'); // Hoja de descripciones de RAs
    const hojaCriterios = ss.getSheetByName('CRITERIOS');   // Hoja de descripciones de CEs

    // --- NUEVO: Crear mapas de descripciones al principio para máxima eficiencia ---
    const mapaDescRA = new Map(hojaResultados.getRange("B2:C" + hojaResultados.getLastRow()).getValues().map(([id, desc]) => [String(id || '').trim(), String(desc || '').trim()]));
    const mapaDescCE = new Map(hojaCriterios.getRange("B2:C" + hojaCriterios.getLastRow()).getValues().map(([id, desc]) => [String(id || '').trim(), String(desc || '').trim()]));
    
    // --- CÁLCULO DE FECHAS DE ACTIVIDADES (SIN CAMBIOS) ---
    if (!hojaActividades || hojaActividades.getLastRow() < 2) throw new Error('No hay datos en ACTIVIDADES.');
    const actividades = hojaActividades.getDataRange().getValues();
    const encabezados = actividades.shift();
    const idxCodigo = encabezados.indexOf("Código");
    const idxDuracion = encabezados.indexOf("Duración");
    const idxRA = encabezados.indexOf("Resultado Aprendizaje");
    const idxCE = encabezados.indexOf("Criterio Evaluación");
    if ([idxCodigo, idxDuracion, idxRA, idxCE].includes(-1)) throw new Error('Faltan columnas esenciales en ACTIVIDADES.');
    const festivos = hojaConfiguracion.getRange("B12:Z13").getValues().flat().filter(f => f instanceof Date);
    const fechaInicioCurso = hojaConfiguracion.getRange("B8").getValue();
    const horasPorDia = hojaConfiguracion.getRange("K2:O2").getValues()[0].map(h => parseFloat(String(h).replace(',', '.')) || 0);
    let actividadesOrdenadas = [];
    if (hojaTemp && hojaTemp.getLastRow() > 1) {
        const codigosOrdenados = hojaTemp.getRange(2, 2, hojaTemp.getLastRow() - 1, 1).getValues().flat().filter(Boolean);
        const mapaActividades = new Map(actividades.map(act => [act[idxCodigo], act]));
        codigosOrdenados.forEach(codigo => {
            const actividad = mapaActividades.get(codigo);
            if (actividad) actividadesOrdenadas.push(actividad);
        });
    }
    if (actividadesOrdenadas.length === 0) {
        const idxUnidad = encabezados.indexOf("Unidad Didáctica");
        actividadesOrdenadas = actividades.sort((a,b)=> a[idxUnidad] - b[idxUnidad]);
    }
    const fechasActividades = new Map();
    let semanaActual = new Date(fechaInicioCurso);
    semanaActual.setDate(semanaActual.getDate() - (semanaActual.getDay() === 0 ? 6 : semanaActual.getDay() - 1));
    let actividadIdx = 0;
    let horasRestantesActividad = 0;
    let actividadActual = null;
    while (actividadIdx < actividadesOrdenadas.length) {
        for (let i = 0; i < 5; i++) {
            const dia = new Date(semanaActual);
            dia.setDate(dia.getDate() + i);
            if (festivos.some(f => f.getTime() === dia.getTime()) || !horasPorDia[i]) continue;
            let horasDisponiblesHoy = horasPorDia[i];
            while (horasDisponiblesHoy > 0 && actividadIdx < actividadesOrdenadas.length) {
                if (!actividadActual || horasRestantesActividad <= 0) {
                    actividadActual = actividadesOrdenadas[actividadIdx];
                    const codigo = actividadActual[idxCodigo];
                    horasRestantesActividad = parseFloat(String(actividadActual[idxDuracion]).replace(',', '.')) || 0;
                    if (!fechasActividades.has(codigo)) fechasActividades.set(codigo, { start: dia, end: dia });
                }
                const codigo = actividadActual[idxCodigo];
                fechasActividades.get(codigo).end = dia;
                const horasAsignadas = Math.min(horasRestantesActividad, horasDisponiblesHoy);
                horasRestantesActividad -= horasAsignadas;
                horasDisponiblesHoy -= horasAsignadas;
                if (horasRestantesActividad <= 0.01) {
                    actividadIdx++;
                    actividadActual = null;
                }
            }
        }
        semanaActual.setDate(semanaActual.getDate() + 7);
    }
    
    // --- AGRUPACIÓN Y FORMATEO PARA FRAPPE GANTT (MODIFICADO) ---
    const rangosRA = new Map();
    const rangosCE = new Map();
    actividades.forEach(act => {
        const codigoActividad = act[idxCodigo];
        const fechas = fechasActividades.get(codigoActividad);
        if (!fechas) return;
        const ras = String(act[idxRA] || '').split(/\s*,\s*/).filter(Boolean);
        const ces = String(act[idxCE] || '').split(/\s*,\s*/).filter(Boolean);
        ras.forEach(ra => {
            if (!rangosRA.has(ra)) rangosRA.set(ra, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosRA.get(ra).start) rangosRA.get(ra).start = fechas.start;
                if (fechas.end > rangosRA.get(ra).end) rangosRA.get(ra).end = fechas.end;
            }
        });
        ces.forEach(ce => {
            if (!rangosCE.has(ce)) rangosCE.set(ce, { start: fechas.start, end: fechas.end });
            else {
                if (fechas.start < rangosCE.get(ce).start) rangosCE.get(ce).start = fechas.start;
                if (fechas.end > rangosCE.get(ce).end) rangosCE.get(ce).end = fechas.end;
            }
        });
    });

    const formatearFecha = (fecha) => fecha.toISOString().split('T')[0];
    const ganttTasks = [];
    
    rangosRA.forEach((fechas, ra) => {
        ganttTasks.push({
            id: ra,
            name: ra.substring(ra.indexOf('_') + 1), // Nombre sin prefijo
            description: mapaDescRA.get(ra) || "Descripción no disponible.", // NUEVO CAMPO
            start: formatearFecha(fechas.start),
            end: formatearFecha(fechas.end),
            custom_class: 'bar-ra'
        });
    });

    rangosCE.forEach((fechas, ce) => {
        ganttTasks.push({
            id: ce,
            name: ce.substring(ce.indexOf('_') + 1), // Nombre sin prefijo
            description: mapaDescCE.get(ce) || "Descripción no disponible.", // NUEVO CAMPO
            start: formatearFecha(fechas.start),
            end: formatearFecha(fechas.end),
            custom_class: 'bar-ce'
        });
    });

    // --- ORDENACIÓN INTELIGENTE (SIN CAMBIOS) ---
    ganttTasks.sort((a, b) => {
      const parseCode = (code) => {
        const match = code.match(/^([A-Z0-9]+)_(RA|CE)_?(\d+[A-Z]?)/i);
        if (!match) return [code, '', ''];
        return [match[1], match[2], match[3]];
      };
      const [moduloA, tipoA, idA] = parseCode(a.id);
      const [moduloB, tipoB, idB] = parseCode(b.id);
      if (moduloA < moduloB) return -1; if (moduloA > moduloB) return 1;
      if (tipoA < tipoB) return -1; if (tipoA > tipoB) return 1;
      return idA.localeCompare(idB, undefined, { numeric: true });
    });

    return { success: true, data: ganttTasks };

  } catch (e) {
    Logger.log(e.toString());
    return { success: false, error: e.message };
  }
}