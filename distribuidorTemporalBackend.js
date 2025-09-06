/**
 * =================================================================================
 * ARCHIVO DE CÓDIGO COMPLETO PARA LA HERRAMIENTA DE DISTRIBUCIÓN TEMPORAL
 * Contiene todas las funciones necesarias para el backend.
 * Creado por: Asistente de IA y tu visión
 * Última actualización: Funcionalidad para guardar la tabla en la hoja.
 * =================================================================================
 */


/**
 * Se ejecuta cuando se abre la hoja de cálculo.
 * Añade un menú personalizado para lanzar la herramienta.
 */


/**
 * Crea y muestra el modal con la interfaz de usuario (HTML).
 */
function mostrarDistribuidorTemporal() {
  const html = HtmlService.createHtmlOutputFromFile('distribuidor')
    .setWidth(1000)
    .setHeight(650); // Aumentamos un poco la altura para que quepan los botones cómodamente
  SpreadsheetApp.getUi().showModalDialog(html, 'Distribución Temporal de Actividades');
}


/**
 * Calcula la distribución temporal y guarda los resultados en la caché del script
 * para que las funciones de guardado puedan acceder a ellos.
 * @returns {Array} Un array de objetos que representa la tabla visual para el HTML.
 */
// REEMPLAZA ESTA FUNCIÓN COMPLETA
// REEMPLAZA ESTA FUNCIÓN COMPLETA
function calcularDistribucionTemporal() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaActividades = ss.getSheetByName('ACTIVIDADES');
  const hojaConfiguracion = ss.getSheetByName('CONFIGURACIÓN');
  const hojaUD = ss.getSheetByName('UD');
  const hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');
  if (!hojaActividades || hojaActividades.getLastRow() < 2) return [];
  const actividades = hojaActividades.getDataRange().getValues();
  const encabezados = actividades.shift();
  const idxCodigo = encabezados.indexOf("Código");
  const idxTitulo = encabezados.indexOf("Nombre");
  const idxDuracion = encabezados.indexOf("Duración");
  const idxUnidad = encabezados.indexOf("Unidad Didáctica");
  if ([idxCodigo, idxTitulo, idxDuracion, idxUnidad].includes(-1)) { return []; }
  const mapaUDTitulos = Object.fromEntries(hojaUD.getRange(2, 1, hojaUD.getLastRow() - 1, 2).getValues());
  const festivos = hojaConfiguracion.getRange("B12:Z13").getValues().flat().filter(f => f instanceof Date);
  const fechaInicioCurso = hojaConfiguracion.getRange("B8").getValue();
  const horasPorDia = hojaConfiguracion.getRange("K2:O2").getValues()[0].map(h => parseFloat(String(h).replace(',', '.')) || 0);
  
  const evaluaciones = [
    { nombre: "1ª Evaluación", fecha: hojaConfiguracion.getRange("H1").getValue() },
    { nombre: "2ª Evaluación", fecha: hojaConfiguracion.getRange("H2").getValue() },
    { nombre: "3ª Evaluación", fecha: hojaConfiguracion.getRange("H3").getValue() }
  ].filter(ev => ev.fecha instanceof Date); 
  
  let actividadesOrdenadas = [];
  if (hojaTemp && hojaTemp.getLastRow() > 1) {
    const codigosOrdenados = hojaTemp.getRange(2, 2, hojaTemp.getLastRow() - 1, 1).getValues().flat().filter(Boolean);
    if (codigosOrdenados.length > 0) {
      const mapaActividades = new Map(actividades.map(act => [act[idxCodigo], act]));
      codigosOrdenados.forEach(codigo => {
        const actividad = mapaActividades.get(codigo);
        if (actividad) actividadesOrdenadas.push(actividad);
      });
    }
  }
  if (actividadesOrdenadas.length === 0) {
    const agrupadasPorUD = {};
    actividades.forEach(row => {
      const ud = row[idxUnidad];
      if (!agrupadasPorUD[ud]) agrupadasPorUD[ud] = [];
      agrupadasPorUD[ud].push(row);
    });
    const udsOrdenadas = Object.keys(agrupadasPorUD).map(Number).sort((a, b) => a - b);
    actividadesOrdenadas = udsOrdenadas.flatMap(ud => agrupadasPorUD[ud]);
  }
  if (actividadesOrdenadas.length === 0) return [];

  const resultado = [];
  const fechasCalculadas = new Map();
  let semanaActual = new Date(fechaInicioCurso);
  semanaActual.setDate(semanaActual.getDate() - (semanaActual.getDay() === 0 ? 6 : semanaActual.getDay() - 1));
  let actividadIdx = 0;
  let horasRestantesActividad = 0;
  let actividadActual = null;
  let ultimaUdProcesada = null;
  while (actividadIdx < actividadesOrdenadas.length) {
    let sesiones = 0;
    let actividadesSemanaAcumuladas = {};
    let encabezadosUD = new Set();
    let inicioSemana = new Date(semanaActual);
    let finSemana = new Date(semanaActual);
    finSemana.setDate(finSemana.getDate() + 4);
    for (let i = 0; i < 5; i++) {
      const dia = new Date(semanaActual);
      dia.setDate(dia.getDate() + i);
      if (festivos.some(f => f.getTime() === dia.getTime()) || !horasPorDia[i] || horasPorDia[i] <= 0) continue;
      let horasDisponiblesHoy = horasPorDia[i];
      sesiones++;
      while (horasDisponiblesHoy > 0 && actividadIdx < actividadesOrdenadas.length) {
        if (!actividadActual || horasRestantesActividad <= 0) {
          actividadActual = actividadesOrdenadas[actividadIdx];
          const codigo = actividadActual[idxCodigo];
          horasRestantesActividad = parseFloat(String(actividadActual[idxDuracion]).replace(',', '.')) || 0;
          if (!fechasCalculadas.has(codigo)) {
            fechasCalculadas.set(codigo, { fechaInicio: dia, fechaFin: null });
          }
          const unidadActual = actividadActual[idxUnidad];
          if (ultimaUdProcesada !== unidadActual) {
            const titulo = mapaUDTitulos[unidadActual] || `Unidad ${unidadActual}`;
            encabezadosUD.add(`UD ${unidadActual}. ${titulo}`);
            ultimaUdProcesada = unidadActual;
          }
        }
        const horasAsignadas = Math.min(horasRestantesActividad, horasDisponiblesHoy);
        const codigo = actividadActual[idxCodigo];
        const nombre = actividadActual[idxTitulo];
        if (!actividadesSemanaAcumuladas[codigo]) {
          actividadesSemanaAcumuladas[codigo] = { nombre: nombre, horas: 0 };
        }
        actividadesSemanaAcumuladas[codigo].horas += horasAsignadas;
        horasRestantesActividad -= horasAsignadas;
        horasDisponiblesHoy -= horasAsignadas;
        if (horasRestantesActividad <= 0.01) {
           if (fechasCalculadas.has(codigo)) {
             fechasCalculadas.get(codigo).fechaFin = dia;
           }
           actividadIdx++;
           actividadActual = null;
        }
      }
    }
    let actividadesSemanaFormateadas = [...encabezadosUD];
    for (const codigo in actividadesSemanaAcumuladas) {
      const act = actividadesSemanaAcumuladas[codigo];
      actividadesSemanaFormateadas.push(`Act ${codigo}. ${act.nombre}: ${act.horas.toFixed(1)}h`);
    }

    let eventoDeLaSemana = null;
    for (const ev of evaluaciones) {
      if (ev.fecha >= inicioSemana && ev.fecha <= finSemana) {
        // --- MODIFICADO: Ahora pasamos el objeto completo ---
        eventoDeLaSemana = {
          nombre: ev.nombre,
          // Guardamos la fecha en formato ISO para pasarla al cliente sin problemas de zona horaria
          fecha: ev.fecha.toISOString() 
        };
        break;
      }
    }

    if (sesiones > 0) {
      resultado.push({
        mes: inicioSemana.toLocaleString('es-ES', { month: 'long' }),
        semana: `Del ${('0' + inicioSemana.getDate()).slice(-2)} al ${('0' + finSemana.getDate()).slice(-2)}`,
        sesiones,
        actividades: actividadesSemanaFormateadas,
        evento: eventoDeLaSemana
      });
    }
    semanaActual.setDate(semanaActual.getDate() + 7);
  }
  const datosParaCacheFechas = Array.from(fechasCalculadas.entries()).map(([codigo, fechas]) => ({
      codigo,
      fechaInicio: fechas.fechaInicio.toISOString(),
      fechaFin: fechas.fechaFin ? fechas.fechaFin.toISOString() : fechas.fechaInicio.toISOString()
  }));
  CacheService.getScriptCache().put('fechasCalculadas', JSON.stringify(datosParaCacheFechas), 21600);
  CacheService.getScriptCache().put('tablaTemporalizacion', JSON.stringify(resultado), 21600);
  return resultado;
}


/**
 * Lee las fechas de la caché y las escribe en la hoja ACTIVIDADES.
 * @returns {string} Mensaje de éxito o error.
 */
function guardarFechasEnActividades() {
  try {
    const cache = CacheService.getScriptCache();
    const cachedData = cache.get('fechasCalculadas');
    if (!cachedData) {
      return 'Error: No se encontraron fechas calculadas. Por favor, primero visualiza la distribución.';
    }
    const fechasPorCodigo = new Map(
      JSON.parse(cachedData).map(item => [item.codigo, {
        fechaInicio: new Date(item.fechaInicio),
        fechaFin: new Date(item.fechaFin)
      }])
    );
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = ss.getSheetByName('ACTIVIDADES');
    const rango = hoja.getRange(1, 1, hoja.getLastRow(), hoja.getLastColumn());
    const data = rango.getValues();
    const headers = data[0];
    const idxCodigo = headers.indexOf('Código');
    const idxFechaInicio = headers.indexOf('Fecha Inicio');
    const idxFechaFin = headers.indexOf('Fecha Fin');
    if (idxFechaInicio === -1 || idxFechaFin === -1) {
      return "Error: No se encontraron las columnas 'Fecha Inicio' y/o 'Fecha Fin' en la hoja ACTIVIDADES.";
    }
    for (let i = 1; i < data.length; i++) {
      const codigo = data[i][idxCodigo];
      if (fechasPorCodigo.has(codigo)) {
        const fechas = fechasPorCodigo.get(codigo);
        data[i][idxFechaInicio] = fechas.fechaInicio;
        data[i][idxFechaFin] = fechas.fechaFin;
      }
    }
    rango.setValues(data);
    return '¡Éxito! Las fechas de inicio y fin han sido registradas en la hoja ACTIVIDADES.';
  } catch (e) {
    return `Se ha producido un error: ${e.message}`;
  }
}


/**
 * Lee los datos de la tabla temporal desde la caché y los escribe
 * en la hoja TEMPORALIZACIÓN a partir de la celda E1.
 * @returns {string} Mensaje de éxito o error.
 */
// REEMPLAZA ESTA FUNCIÓN COMPLETA
function guardarTablaEnTemporalizacion() {
  try {
    const cache = CacheService.getScriptCache();
    const cachedData = cache.get('tablaTemporalizacion');
    if (!cachedData) return 'Error: No se encontraron datos de la tabla para guardar.';
    
    const tablaData = JSON.parse(cachedData);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = ss.getSheetByName('TEMPORALIZACIÓN');
    if (!hoja) return "Error: No se encontró la hoja TEMPORALIZACIÓN.";
    
    const filasParaEscribir = [];
    filasParaEscribir.push(["Mes", "Semana", "Sesiones", "Actividades Distribuidas"]);
    
    tablaData.forEach(fila => {
      let actividadesEnCelda = fila.actividades.join('\n');
      
      // --- MODIFICADO: Añadir la etiqueta del evento CON FECHA ---
      if (fila.evento) {
        const fechaEvento = new Date(fila.evento.fecha);
        // Formateamos la fecha a dd/mm/yyyy
        const fechaFormateada = `${('0' + fechaEvento.getDate()).slice(-2)}/${('0' + (fechaEvento.getMonth() + 1)).slice(-2)}/${fechaEvento.getFullYear()}`;
        actividadesEnCelda = `--- ${fila.evento.nombre.toUpperCase()} (${fechaFormateada}) ---\n` + actividadesEnCelda;
      }

      filasParaEscribir.push([fila.mes, fila.semana, fila.sesiones, actividadesEnCelda]);
    });
    
    hoja.getRange(1, 5, hoja.getMaxRows(), 4).clearContent();
    const rangoDestino = hoja.getRange(1, 5, filasParaEscribir.length, filasParaEscribir[0].length);
    rangoDestino.setValues(filasParaEscribir);
    rangoDestino.setFontFamily("Arial").setVerticalAlignment("top");
    hoja.getRange(1, 8, hoja.getMaxRows(), 1).setWrap(true);
    
    return '¡Éxito! La tabla de distribución ha sido guardada en la hoja TEMPORALIZACIÓN.';
  } catch (e) {
    return `Se ha producido un error: ${e.message}`;
  }
}