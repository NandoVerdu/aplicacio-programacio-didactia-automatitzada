

/**
 * Rellena las hojas OBJETIVOS y COMPETENCIAS basándose en el perfil seleccionado.
 * @param {string} perfilSeleccionado El nombre del perfil (ej: "Administración y Gestión").
 */
function actualizarHojasPorPerfil2(perfilSeleccionado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  ss.toast(`Actualizando para '${perfilSeleccionado}'...`, 'Procesando', 5);

  const datosDelPerfil = DATOS_POR_PERFIL[perfilSeleccionado];

  if (!datosDelPerfil) {
    ss.toast(`Perfil '${perfilSeleccionado}' no encontrado.`, 'Error', 5);
    return;
  }

  const hojaObjetivos = ss.getSheetByName("OBJETIVOS");
  const hojaCompetencias = ss.getSheetByName("COMPETENCIAS");

  function rellenarHojaChecklist(hoja, datosArray) {
    if (!hoja) return;
    if (hoja.getLastRow() > 1) {
      hoja.getRange("A2:B" + hoja.getMaxRows()).clearContent();
    }
    if (datosArray && datosArray.length > 0) {
      const valoresParaHoja = datosArray.map(texto => [false, texto]);
      hoja.getRange(2, 1, valoresParaHoja.length, 2).setValues(valoresParaHoja);
    }
  }

  rellenarHojaChecklist(hojaObjetivos, datosDelPerfil.objetivos);
  rellenarHojaChecklist(hojaCompetencias, datosDelPerfil.competencias);
  
  ss.toast('¡Hojas actualizadas!', 'Completado', 3);
}

function actualizarHojasPorPerfil(perfilSeleccionado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  ss.toast(`Actualizando para '${perfilSeleccionado}'...`, 'Procesando', 5);

  const datosDelPerfil = DATOS_POR_PERFIL[perfilSeleccionado];

  if (!datosDelPerfil) {
    ss.toast(`Perfil '${perfilSeleccionado}' no encontrado.`, 'Error', 5);
    return;
  }

  const hojaObjetivos = ss.getSheetByName("OBJETIVOS");
  const hojaCompetencias = ss.getSheetByName("COMPETENCIAS");

  /**
   * Función auxiliar para limpiar y rellenar una hoja de checklist de forma precisa.
   * @param {Sheet} hoja La hoja a rellenar.
   * @param {string[]} datosArray El array de textos a escribir.
   */
  function rellenarHojaChecklist(hoja, datosArray) {
    if (!hoja) {
      Logger.log(`Advertencia: La hoja '${hoja.getName()}' no fue encontrada.`);
      return;
    }
    
    // 1. Limpiar solo el rango de datos antiguos.
    const ultimaFilaConDatos = hoja.getLastRow();
    if (ultimaFilaConDatos > 1) {
      hoja.getRange(2, 1, ultimaFilaConDatos - 1, 2).clear({contentsOnly: true});
    }
    
    // Solo proceder si hay nuevos datos para escribir.
    if (datosArray && datosArray.length > 0) {
      const numeroDeFilas = datosArray.length;
      
      // --- SOLUCIÓN: APLICAR FORMATO SOLO AL RANGO NECESARIO ---
      // 2. Definir el rango exacto que ocuparán los nuevos checkboxes.
      const rangoCheckboxes = hoja.getRange(2, 1, numeroDeFilas, 1); // Columna A, desde la fila 2, N filas de alto.

      // 3. Crear y aplicar la regla de validación a ese rango específico.
      const reglaCheckbox = SpreadsheetApp.newDataValidation().requireCheckbox().build();
      rangoCheckboxes.setDataValidation(reglaCheckbox);
      
      // 4. Preparar y escribir los nuevos datos en el rango A:B
      const valoresParaHoja = datosArray.map(texto => [false, texto]);
      hoja.getRange(2, 1, numeroDeFilas, 2).setValues(valoresParaHoja);
    }
  }

  // Ejecutamos la función para cada hoja
  rellenarHojaChecklist(hojaObjetivos, datosDelPerfil.objetivos);
  rellenarHojaChecklist(hojaCompetencias, datosDelPerfil.competencias);
  
  ss.toast('¡Hojas actualizadas!', 'Completado', 3);
}