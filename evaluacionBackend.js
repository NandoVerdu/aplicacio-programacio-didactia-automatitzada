function mostrarDistribuidorEvaluacion() {
  const html = HtmlService.createHtmlOutputFromFile('evaluacion')
    .setWidth(1100)
    .setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, 'Distribución de RAs y CEs por Actividad');
}


function calcularDistribucionEvaluacion() {
  try { // Envolvemos todo en un bloque try...catch para capturar cualquier error
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaActividades = ss.getSheetByName('ACTIVIDADES');
    const hojaConfiguracion = ss.getSheetByName('CONFIGURACIÓN');
    const hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');
    
    if (!hojaActividades || hojaActividades.getLastRow() < 2) {
      throw new Error('La hoja "ACTIVIDADES" no existe o no tiene datos.');
    }
    const actividades = hojaActividades.getDataRange().getValues();
    const encabezados = actividades.shift();
    
    // Nombres de columna que esperamos
    const columnasRequeridas = {
      codigo: "Código",
      titulo: "Nombre",
      duracion: "Duración",
      ra: "Resultado Aprendizaje",
      ce: "Criterio Evaluación"
    };

    const idx = {
      codigo: encabezados.indexOf(columnasRequeridas.codigo),
      titulo: encabezados.indexOf(columnasRequeridas.titulo),
      duracion: encabezados.indexOf(columnasRequeridas.duracion),
      ra: encabezados.indexOf(columnasRequeridas.ra),
      ce: encabezados.indexOf(columnasRequeridas.ce)
    };

    // Verificación robusta de encabezados
    const columnasFaltantes = Object.keys(idx).filter(key => idx[key] === -1);
    if (columnasFaltantes.length > 0) {
      const nombresFaltantes = columnasFaltantes.map(key => `"${columnasRequeridas[key]}"`).join(', ');
      throw new Error(`Error: No se encontraron las siguientes columnas en la hoja ACTIVIDADES: ${nombresFaltantes}.`);
    }

    // El resto de la función es igual...
    const festivos = hojaConfiguracion.getRange("B12:Z13").getValues().flat().filter(f => f instanceof Date);
    const fechaInicioCurso = hojaConfiguracion.getRange("B8").getValue();
    const horasPorDia = hojaConfiguracion.getRange("K2:O2").getValues()[0].map(h => parseFloat(String(h).replace(',', '.')) || 0);

    let actividadesOrdenadas = [];
    if (hojaTemp && hojaTemp.getLastRow() > 1) {
      const codigosOrdenados = hojaTemp.getRange(2, 2, hojaTemp.getLastRow() - 1, 1).getValues().flat().filter(Boolean);
      if (codigosOrdenados.length > 0) {
        const mapaActividades = new Map(actividades.map(act => [act[idx.codigo], act]));
        codigosOrdenados.forEach(codigo => {
          const actividad = mapaActividades.get(codigo);
          if (actividad) actividadesOrdenadas.push(actividad);
        });
      }
    }
    if (actividadesOrdenadas.length === 0) {
       actividadesOrdenadas = actividades.sort((a,b) => a[idx.unidad] - b[idx.unidad]);
    }
    if (actividadesOrdenadas.length === 0) return { success: true, data: [] }; // Devolvemos un objeto con estado
    
    const resultado = [];
    let semanaActual = new Date(fechaInicioCurso);
    semanaActual.setDate(semanaActual.getDate() - (semanaActual.getDay() === 0 ? 6 : semanaActual.getDay() - 1));
    let actividadIdx = 0;
    let horasRestantesActividad = 0;
    let actividadActual = null;
    
    while (actividadIdx < actividadesOrdenadas.length) {
      let sesiones = 0;
      const actividadesDeLaSemana = new Map();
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
            horasRestantesActividad = parseFloat(String(actividadActual[idx.duracion]).replace(',', '.')) || 0;
          }
          const codigo = actividadActual[idx.codigo];
          if (!actividadesDeLaSemana.has(codigo)) {
             const ras = String(actividadActual[idx.ra] || '').split(/\s*,\s*/).filter(Boolean);
             const ces = String(actividadActual[idx.ce] || '').split(/\s*,\s*/).filter(Boolean);
             actividadesDeLaSemana.set(codigo, {
                 nombre: actividadActual[idx.titulo],
                 ras: ras,
                 ces: ces
             });
          }
          const horasAsignadas = Math.min(horasRestantesActividad, horasDisponiblesHoy);
          horasRestantesActividad -= horasAsignadas;
          horasDisponiblesHoy -= horasAsignadas;
          if (horasRestantesActividad <= 0.01) {
             actividadIdx++;
             actividadActual = null;
          }
        }
      }
      if (sesiones > 0 && actividadesDeLaSemana.size > 0) {
        resultado.push({
          mes: inicioSemana.toLocaleString('es-ES', { month: 'long' }),
          semana: `Del ${('0' + inicioSemana.getDate()).slice(-2)} al ${('0' + finSemana.getDate()).slice(-2)}`,
          actividades: Array.from(actividadesDeLaSemana.values())
        });
      }
      semanaActual.setDate(semanaActual.getDate() + 7);
    }
    // Devolvemos un objeto indicando éxito y los datos
    return { success: true, data: resultado };

  } catch (e) {
    // Si ocurre cualquier error, lo capturamos y lo devolvemos al cliente
    Logger.log(e.toString());
    return { success: false, error: e.message };
  }
}