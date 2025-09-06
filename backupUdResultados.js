// =========================================================================
// ARCHIVO DE CÓDIGO COMPLETO Y DEFINITIVO (VERSIÓN "RESPETAR LA PLANTILLA")
// =========================================================================

/**
 * Disparador que se activa al editar la hoja.
 */
function onEdit(e) {
  const hojaActiva = e.source.getActiveSheet();
  const nombreHoja = hojaActiva.getName();
  const celdaEditadaA1 = e.range.getA1Notation();
  const celdasRelevantes = ["B2", "B3"];
  
  if (nombreHoja === "UNIDADES DIDÁCTICAS" && celdasRelevantes.includes(celdaEditadaA1)) {
    actualizarUnidadDidactica();
  }

  if (e.range.getSheet().getName() === "CONFIGURACIÓN" && e.range.getA1Notation() === "D4") {
  actualizarHojasPorPerfil(e.value);
}

}

/**
 * Función MAESTRA que actualiza TODA la hoja "UNIDADES DIDÁCTICAS".
 */
function actualizarUnidadDidactica() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // OBTENCIÓN DE HOJAS
    const hojaDestino = ss.getSheetByName("UNIDADES DIDÁCTICAS");
    const hojaConfig = ss.getSheetByName("CONFIGURACIÓN");
    const hojaUD = ss.getSheetByName("UD");
    const hojaResultados = ss.getSheetByName("RESULTADOS");
    const hojaCriterios = ss.getSheetByName("CRITERIOS");
    const hojaContenidos = ss.getSheetByName("CONTENIDOS");
    const hojaActividades = ss.getSheetByName("ACTIVIDADES");
    const hojaCompetencias = ss.getSheetByName("COMPETENCIAS");

    if (!hojaDestino || !hojaConfig || !hojaUD || !hojaResultados || !hojaCriterios || !hojaContenidos || !hojaActividades || !hojaCompetencias) {
      return;
    }
    
    const udSeleccionada = hojaDestino.getRange("B2").getValue();
    
    limpiarHojaUnidadesDidacticas(hojaDestino);

    if (!udSeleccionada) return;

    // --- 1. RELLENAR CABECERA ---
    hojaDestino.getRange('C3').setValue(hojaConfig.getRange('D3').getValue());
    hojaDestino.getRange('D3').setValue(hojaConfig.getRange('D2').getValue());
    hojaDestino.getRange('F3').setValue(hojaConfig.getRange('B2').getValue());
    
    const datosUD = hojaUD.getRange("A2:G" + hojaUD.getLastRow()).getValues();
    const filaUDSeleccionada = datosUD.find(fila => String(fila[0]).trim() == String(udSeleccionada).trim());
    if (!filaUDSeleccionada) {
      hojaDestino.getRange("A1").setValue(`UD ${udSeleccionada} - No encontrada`);
      return;
    }

    const [idUD, tituloUD, justificacionUD, rasCrudos, cesCrudos, contenidosCrudos, valorG] = filaUDSeleccionada;
    hojaDestino.getRange("A1").setValue(tituloUD ? `UD ${idUD}. ${tituloUD}` : `UD ${idUD}`);
    hojaDestino.getRange("B4").setValue(justificacionUD || '');
    hojaDestino.getRange('G3').setValue(valorG || '');

    // --- 2. CÁLCULO DE PESO % DE LA UD ---
    const datosActividades = hojaActividades.getDataRange().getValues();
    const encabezadosAct = datosActividades.shift();
    const idxDuracion = encabezadosAct.indexOf("Duración");
    const idxUD = encabezadosAct.indexOf("Unidad Didáctica");
    
    const totalHorasCurso = datosActividades.reduce((sum, fila) => sum + (parseFloat(String(fila[idxDuracion] || '0').replace(',', '.')) || 0), 0);
    const actividadesDeLaUD = datosActividades.filter(fila => String(fila[idxUD]).trim() == String(udSeleccionada).trim());
    const totalHorasUD = actividadesDeLaUD.reduce((sum, fila) => sum + (parseFloat(String(fila[idxDuracion] || '0').replace(',', '.')) || 0), 0);
    const pesoPorcentualUD = (totalHorasCurso > 0) ? (totalHorasUD / totalHorasCurso) * 100 : 0;
    const porcentajeEntero = Math.round(pesoPorcentualUD);
    const textoFormateado = String(porcentajeEntero).padStart(3, '0') + '%';
    hojaDestino.getRange('I3').setValue(textoFormateado);
    
    // --- 3. RELLENAR RAs, CEs Y CONTENIDOS ---
    const mapaDescripcionesRA = new Map(hojaResultados.getRange("B2:C" + hojaResultados.getLastRow()).getValues().map(([id, desc]) => [String(id || '').trim(), String(desc || '').trim()]));
    const mapaDescripcionesCE = new Map(hojaCriterios.getRange("B2:D" + hojaCriterios.getLastRow()).getValues().map(([id, , desc]) => [String(id || '').trim(), String(desc || '').trim()]));
    const mapaDescripcionesCO = new Map(hojaContenidos.getRange("B2:D" + hojaContenidos.getLastRow()).getValues().map(([id, , desc]) => [String(id || '').trim(), String(desc || '').trim()]));
    const rasUnicosOrdenados = [...new Set(String(rasCrudos || '').split(/\s*,\s*/).filter(Boolean))].sort();
    
    for (let i = 0; i < Math.min(rasUnicosOrdenados.length, 7); i++) {
      const raIDCompleto = rasUnicosOrdenados[i];
      const raIDLimpio = raIDCompleto.substring(raIDCompleto.indexOf('_') + 1);
      const raDesc = mapaDescripcionesRA.get(raIDCompleto) || "Descripción no encontrada.";
      hojaDestino.getRange(6 + i, 1).setValue(`${raIDLimpio} – ${raDesc}`);
      const matchRA = raIDCompleto.match(/_RA_(\d+)/);
      if (!matchRA) continue;
      const numeroRA = matchRA[1];
      const regexCE = new RegExp(`_CE${numeroRA}[A-Z]`, 'i');
      const criteriosDelRA = String(cesCrudos || '').split(/\s*,\s*/).filter(ceID => regexCE.test(ceID)).map(ceIDCompleto => `${ceIDCompleto.substring(ceIDCompleto.indexOf('_') + 1)} – ${mapaDescripcionesCE.get(ceIDCompleto) || "Descripción no encontrada."}`);
      hojaDestino.getRange(6 + i, 4).setValue(criteriosDelRA.join('\n\n')).setWrap(true);
      const regexCO = new RegExp(`_CO${numeroRA}[A-Z]`, 'i');
      const contenidosDelRA = String(contenidosCrudos || '').split(/\s*,\s*/).filter(coID => regexCO.test(coID)).map(coIDCompleto => `${coIDCompleto.substring(coIDCompleto.indexOf('_') + 1)} – ${mapaDescripcionesCO.get(coIDCompleto) || "Descripción no encontrada."}`);
      hojaDestino.getRange(6 + i, 7).setValue(contenidosDelRA.join('\n\n')).setWrap(true);
    }

    // === 4. RELLENAR COMPETENCIAS (VERSIÓN FINAL SIN BULLETS) ===
    const datosCompetencias = hojaCompetencias.getRange("A2:E" + hojaCompetencias.getLastRow()).getValues();
    const competenciasProfesionales = [];
    const competenciasEmpleabilidad = [];
    datosCompetencias.forEach(fila => {
      const [checkbox, descripcion, resumen, clasificacion, uds] = fila;
      if (checkbox === true) {
        const udsAsociadas = String(uds || '').split(',').map(ud => ud.trim());
        if (udsAsociadas.includes(String(udSeleccionada))) {
          const textoAMostrar = resumen || descripcion;
          if (clasificacion === 'Profesionales') competenciasProfesionales.push(textoAMostrar);
          else if (clasificacion === 'Empleabilidad') competenciasEmpleabilidad.push(textoAMostrar);
        }
      }
    });

    const aplicarFormatoCompetencias = (celdaA1, competencias) => {
      if (competencias.length > 0) {
        const celda = hojaDestino.getRange(celdaA1);
        
        // 1. Construir el texto completo con saltos de línea (SIN VIÑETAS)
        const textoConFormato = competencias.join('\n');
        
        // 2. Crear el estilo (solo color)
        const estilo = SpreadsheetApp.newTextStyle()
          .setForegroundColor("#1155cc")
          .build();
        
        // 3. Crear el objeto RichTextValue
        const richText = SpreadsheetApp.newRichTextValue()
          .setText(textoConFormato)
          .setTextStyle(0, textoConFormato.length, estilo)
          .build();
        
        // 4. Aplicar a la celda (SIN .setLineSpacing)
        celda.setRichTextValue(richText).setWrap(true);
      }
    };
    
    aplicarFormatoCompetencias("A15", competenciasProfesionales);
    aplicarFormatoCompetencias("F15", competenciasEmpleabilidad);

    // === 5. RELLENAR ACTIVIDADES Y SUS DETALLES (SIN CAMBIOS) ===
    const findHeaderIndex = (headers, names) => {
        for (const name of names) { const index = headers.indexOf(name); if (index !== -1) return index; } return -1;
    };
    const idxAct = {
      codigo: findHeaderIndex(encabezadosAct, ["Código"]), nombre: findHeaderIndex(encabezadosAct, ["Nombre"]),
      duracion: findHeaderIndex(encabezadosAct, ["Duración"]), metodologia: findHeaderIndex(encabezadosAct, ["Metodologia"]),
      instrumentos: findHeaderIndex(encabezadosAct, ["Instrumentos Evaluación"]), recursos: findHeaderIndex(encabezadosAct, ["Recursos TIC", "HerramientasTic", "Recursos"]),
      fechaInicio: 12, fechaFin: 13
    };
    if (actividadesDeLaUD.length > 0) {
      actividadesDeLaUD.forEach((fila, i) => {
        const duracionActividad = parseFloat(String(fila[idxAct.duracion] || '0').replace(',', '.')) || 0;
        const pesoActividad = (totalHorasUD > 0) ? (duracionActividad / totalHorasUD) * 100 : 0;
        const textoPeso = `(${pesoActividad.toFixed(2).replace('.',',')}%)`;
        const descripcionConPeso = `${fila[idxAct.codigo]} – ${fila[idxAct.nombre]} ${textoPeso}`;
        const parseSpanishDate = (dateValue) => {
          if (dateValue instanceof Date) return dateValue;
          if (typeof dateValue !== 'string' || dateValue.split('/').length !== 3) return null;
          const parts = dateValue.split('/');
          return new Date(parts[2], parts[1] - 1, parts[0]);
        };
        const filaDestino = 19 + i;
        hojaDestino.getRange(filaDestino, 1).setValue(parseSpanishDate(fila[idxAct.fechaInicio])).setNumberFormat("dd/mm/yyyy");
        hojaDestino.getRange(filaDestino, 2).setValue(parseSpanishDate(fila[idxAct.fechaFin])).setNumberFormat("dd/mm/yyyy");
        hojaDestino.getRange(filaDestino, 3).setValue(descripcionConPeso);
        hojaDestino.getRange(filaDestino, 6).setValue(fila[idxAct.metodologia] || '');
        hojaDestino.getRange(filaDestino, 7).setValue(fila[idxAct.instrumentos] || '');
        hojaDestino.getRange(filaDestino, 9).setValue(fila[idxAct.recursos] || '');
      });
    }

  } catch (e) {
    Logger.log(`Error en actualizarUnidadDidactica: ${e.message}\n${e.stack}`);
    SpreadsheetApp.getUi().alert(`Se ha producido un error inesperado: ${e.message}.`);
  }
}


/**
 * Función auxiliar para limpiar los rangos de la hoja "UNIDADES DIDÁCTICAS".
 * Esta versión SOLO limpia el contenido, no toca el formato ni las celdas combinadas.
 */
function limpiarHojaUnidadesDidacticas(hojaDestino) {
  if (!hojaDestino) return;

  // Limpiar celdas individuales o la primera celda de un rango combinado
  hojaDestino.getRange("A1").clearContent();
  hojaDestino.getRange("B4").clearContent();
  hojaDestino.getRange("C3:I3").clearContent();
  
  // Limpiar los bloques de RAs, CEs y Contenidos
  hojaDestino.getRange("A6:A12").clearContent();
  hojaDestino.getRange("D6:D12").clearContent();
  hojaDestino.getRange("G6:G12").clearContent();
  
  // Limpiar los bloques de Competencias
  hojaDestino.getRange("A15").clearContent();
  hojaDestino.getRange("F15").clearContent();
  
  // Limpiar toda la sección de actividades de forma dinámica
  const ultimaFila = hojaDestino.getLastRow();
  if (ultimaFila >= 19) {
    hojaDestino.getRange(`A19:I${ultimaFila}`).clearContent();
  }
}