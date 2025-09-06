// =========================================================================
// ==      AÑADE ESTA NUEVA FUNCIÓN AUXILIAR A TU ARCHIVO .GS             ==
// =========================================================================

/**
 * Función auxiliar que calcula y devuelve los datos para la tabla de distribución.
 * Es reutilizada por el modal y por el generador de documentos.
 * @returns {Array} Array de objetos, cada uno representando una semana.
 */
function obtenerDatosTablaDistribucion() {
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
  if ([idxCodigo, idxTitulo, idxDuracion, idxUnidad].includes(-1)) throw new Error('Faltan columnas esenciales en ACTIVIDADES para generar la tabla.');
  const mapaUDTitulos = Object.fromEntries(hojaUD.getRange(2, 1, hojaUD.getLastRow() - 1, 2).getValues());
  const festivos = hojaConfiguracion.getRange("B12:Z13").getValues().flat().filter(f => f instanceof Date);
  const fechaInicioCurso = hojaConfiguracion.getRange("B8").getValue();
  const horasPorDia = hojaConfiguracion.getRange("K2:O2").getValues()[0].map(h => parseFloat(String(h).replace(',', '.')) || 0);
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
          horasRestantesActividad = parseFloat(String(actividadActual[idxDuracion]).replace(',', '.')) || 0;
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
    if (sesiones > 0) {
      resultado.push({
        mes: inicioSemana.toLocaleString('es-ES', { month: 'long' }),
        semana: `Del ${('0' + inicioSemana.getDate()).slice(-2)} al ${('0' + finSemana.getDate()).slice(-2)}`,
        sesiones,
        actividades: actividadesSemanaFormateadas,
      });
    }
    semanaActual.setDate(semanaActual.getDate() + 7);
  }
  return resultado;
}