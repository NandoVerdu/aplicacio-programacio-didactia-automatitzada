const FECHAS_FORMACION_EMPRESA = [
  { "curso": "1", "inicio": new Date(2026, 3, 20), "fin":  new Date(2026, 4, 29) }, // Mes 3 = Abril, Mes 4 = Mayo
  { "curso": "2", "inicio": new Date(2025, 11, 15), "fin":  new Date(2026, 1, 27)  } // Mes 11 = Dic, Mes 1 = Feb
];

function showAdvancedDialog() {
  const html = HtmlService.createHtmlOutputFromFile('DialogInicial.html')
      .setWidth(10000)
      .setHeight(10000);
  SpreadsheetApp.getUi().showModalDialog(html, 'Asistente de Programación');
}


function getFamiliasProfesionales() {
  const familias = new Set(ciclosFormativosConDetalles.map(ciclo => ciclo.familia));
  return Array.from(familias).sort();
}

/**
 * 2. Devuelve los ciclos que pertenecen a una familia específica.
 */
function getCiclosPorFamilia(nombreFamilia) {
  return ciclosFormativosConDetalles
    .filter(ciclo => ciclo.familia === nombreFamilia)
    .map(ciclo => ({ nombre: ciclo.nombre, color: ciclo.color }));
}

/**
 * 3. Devuelve los cursos (ej: [1, 2]) para un ciclo específico, usando los datos de distribución.
 */
function getCursosPorCiclo(nombreCiclo) {
  const distribucion = distribucionesCiclos.find(d => d.nombreCiclo === nombreCiclo);
  if (!distribucion || !distribucion.cursos) return [];
  return distribucion.cursos.map(c => c.curso);
}

/**
 * 4. Devuelve los módulos para un curso específico de un ciclo.
 */
function getModulosPorCurso(nombreCiclo, numeroCurso) {
  const distribucion = distribucionesCiclos.find(d => d.nombreCiclo === nombreCiclo);
  if (!distribucion || !distribucion.cursos) return [];
  
  const cursoData = distribucion.cursos.find(c => c.curso == numeroCurso);
  if (!cursoData || !cursoData.modulos) return [];
  
  // Devolvemos la información completa de la tabla de distribución
  return cursoData.modulos;
}

/**
 * Devuelve el objeto completo (pedagógico) de un módulo para mostrar sus detalles.
 */
function getModuleDetails(nombreCiclo, codigoModulo) {
    const ciclo = ciclosFormativosConDetalles.find(c => c.nombre === nombreCiclo);
    if (!ciclo) return null;
    return ciclo.modulos.find(m => m.codigo === codigoModulo) || null;
}


// En Code.gs


function getCombinedModuleData(nombreCiclo, codigoModulo, numeroCurso) {
  // 1. Obtener detalles pedagógicos y la familia
  const cicloDetalles = ciclosFormativosConDetalles.find(c => c.nombre === nombreCiclo);
  if (!cicloDetalles) return null;
  const moduloDetails = cicloDetalles.modulos.find(m => m.codigo === codigoModulo);
  if (!moduloDetails) return null;
  
  // Extraemos la familia directamente del objeto principal del ciclo
  const familiaProfesional = cicloDetalles.familia || "No definida";

  // 2. Obtener datos de distribución (horas y abreviatura)
  const distribucionCiclo = distribucionesCiclos.find(d => d.nombreCiclo === nombreCiclo);
  let distribucionInfo = null;
  if (distribucionCiclo) {
    const cursoData = distribucionCiclo.cursos.find(c => c.curso == numeroCurso);
    if (cursoData) {
      distribucionInfo = cursoData.modulos.find(m => m.codigo === codigoModulo);
    }
  }

  // 3. Combinar todo en un solo objeto, asegurando que familia y curso estén presentes
  return {
    ...moduloDetails,                    // RAs, criterios, contenidos, nombre, codigo...
    cicloNombre: nombreCiclo,            // Nombre del ciclo
    familia: familiaProfesional,         // <-- AÑADIDO: La familia profesional
    distribucion: {                      // Objeto de distribución
        ...distribucionInfo,             // horasSemanales, horasTotales, abreviatura...
        curso: numeroCurso               // <-- AÑADIDO: El número del curso
    }
  };
}






function registrarDatosEnHoja(combinedModuleData, cursoSeleccionado) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) {
      throw new Error("No hay una hoja de cálculo activa. El script debe estar asociado a una hoja.");
    }

    // --- OBTENCIÓN DE DATOS DEL OBJETO ---
    const nombreCiclo = combinedModuleData.cicloNombre || "No definido";
    const familia = combinedModuleData.familia || "No definida";
    const abreviatura = combinedModuleData.distribucion ? combinedModuleData.distribucion.abreviatura : "MOD";
    const nombreModulo = combinedModuleData.nombre || "No definido";
    const codigoModulo = combinedModuleData.codigo || "N/A";
    const horasSemanales = combinedModuleData.distribucion ? combinedModuleData.distribucion.horasSemanales : "N/A";
    const horasTotales = combinedModuleData.distribucion ? combinedModuleData.distribucion.horasTotales : "N/A";
    const curso = combinedModuleData.distribucion ? combinedModuleData.distribucion.curso : "N/A";

    // --- NOMBRES DE LAS HOJAS ---
    const hojaConfigNombre = "CONFIGURACIÓN";
    const hojaObjetivosNombre = "OBJETIVOS";
    const hojaCompetenciasNombre = "COMPETENCIAS";
    const hojaResultadosNombre = "Resultados";
    const hojaCriteriosNombre = "CRITERIOS";
    const hojaContenidosNombre = "Contenidos";

    // --- FUNCIÓN AUXILIAR PARA PREPARAR LAS HOJAS ---
    const prepareSheet = (sheetName, headers) => {
      let sheet = spreadsheet.getSheetByName(sheetName);
      if (!sheet) {
        sheet = spreadsheet.insertSheet(sheetName);
        if (headers && headers.length > 0) {
            sheet.appendRow(headers);
            sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
        }
      } else {
        const lastRow = sheet.getLastRow();
        if (lastRow > 1) {
            sheet.getRange(2, 1, lastRow - 1, sheet.getMaxColumns()).clear({contentsOnly: true, validations: true});
        }
      }
      return sheet;
    };
    
    // --- GESTIÓN DE LA HOJA DE CONFIGURACIÓN ---
    let hojaConfig = spreadsheet.getSheetByName(hojaConfigNombre);
    if (!hojaConfig) {
      hojaConfig = spreadsheet.insertSheet(hojaConfigNombre);
      hojaConfig.getRange("A1").setValue("Módulo:");
      hojaConfig.getRange("A2").setValue("Abreviatura:");
      hojaConfig.getRange("A3").setValue("Código:");
      hojaConfig.getRange("A5").setValue("Horas:");
      hojaConfig.getRange("A10").setValue("Inicio Formación Empresa:");
      hojaConfig.getRange("A11").setValue("Fin Formación Empresa:");
      hojaConfig.getRange("C2").setValue("Curso:");
      hojaConfig.getRange("C3").setValue("Ciclo:");
      hojaConfig.getRange("C4").setValue("Familia:");
      hojaConfig.getRangeList(['A1', 'A2', 'A3', 'A5', 'A10', 'A11', 'C2', 'C3', 'C4']).setFontWeight("bold");
    }
    hojaConfig.getRange("B1").setValue(nombreModulo);
    hojaConfig.getRange("B2").setValue(abreviatura);
    hojaConfig.getRange("B3").setValue(codigoModulo);
    hojaConfig.getRange("B5").setValue(`${horasSemanales} h/sem / ${horasTotales} h`);
    hojaConfig.getRange("D2").setValue(curso);
    hojaConfig.getRange("D3").setValue(nombreCiclo);
    hojaConfig.getRange("D4").setValue(familia);

    // --- LÓGICA DE FECHAS (LIMPIA Y DIRECTA) ---
    const datosCurso = FECHAS_FORMACION_EMPRESA.find(item => item.curso === cursoSeleccionado);
    const celdaInicio = hojaConfig.getRange("B10");
    const celdaFin = hojaConfig.getRange("B11");
    
    if (datosCurso) {
      celdaInicio.setValue(datosCurso.inicio);
      celdaFin.setValue(datosCurso.fin);
    } else {
      celdaInicio.clearContent();
      celdaFin.clearContent();
    }

    // --- GESTIÓN DE OBJETIVOS Y COMPETENCIAS ---
    const perfilData = DATOS_POR_PERFIL[nombreCiclo];
    if (perfilData) {
      const hojaObjetivos = prepareSheet(hojaObjetivosNombre, ["", "Objetivo"]);
      if (perfilData.objetivos) {
        const datosObjetivos = perfilData.objetivos.map(obj => [false, obj]);
        if (datosObjetivos.length > 0) {
            hojaObjetivos.getRange(2, 1, datosObjetivos.length, 2).setValues(datosObjetivos);
            hojaObjetivos.getRange(2, 1, datosObjetivos.length, 1).insertCheckboxes();
        }
      }
      const hojaCompetencias = prepareSheet(hojaCompetenciasNombre, ["", "Competencia"]);
      if (perfilData.competencias) {
        const datosCompetencias = perfilData.competencias.map(comp => [false, comp]);
        if (datosCompetencias.length > 0) {
            hojaCompetencias.getRange(2, 1, datosCompetencias.length, 2).setValues(datosCompetencias);
            hojaCompetencias.getRange(2, 1, datosCompetencias.length, 1).insertCheckboxes();
        }
      }
    }

    // --- GESTIÓN DE RESULTADOS, CRITERIOS Y CONTENIDOS ---
    const hojaResultados = prepareSheet(hojaResultadosNombre, ["Abreviatura", "ID_RA", "Resultado de Aprendizaje"]);
    const hojaCriterios = prepareSheet(hojaCriteriosNombre, ["Abreviatura", "ID_CE", "Resultado de Aprendizaje Asociado", "Criterio de Evaluación"]);
    const hojaContenidos = prepareSheet(hojaContenidosNombre, ["Abreviatura", "ID_CO", "Resultado de Aprendizaje Asociado", "Contenido"]);
    
    if(combinedModuleData.temas) {
      combinedModuleData.temas.forEach((tema, raIndex) => {
        const raNum = raIndex + 1;
        const raId = `${abreviatura}_RA_${raNum}`;
        hojaResultados.appendRow([abreviatura, raId, tema.resultadoAprendizaje]);

        if (tema.criteriosEvaluacion) {
          tema.criteriosEvaluacion.forEach((criterio, ceIndex) => {
            const ceLetra = String.fromCharCode(65 + ceIndex);
            const ceId = `${abreviatura}_CE${raNum}${ceLetra}`;
            hojaCriterios.appendRow([abreviatura, ceId, tema.resultadoAprendizaje, criterio]);
          });
        }
        
        if (tema.contenidos && tema.contenidos.length > 1) {
          const contenidosReales = tema.contenidos.slice(1);
          contenidosReales.forEach((contenido, coIndex) => {
            const coLetra = String.fromCharCode(65 + coIndex);
            const coId = `${abreviatura}_CO${raNum}${coLetra}`;
            hojaContenidos.appendRow([abreviatura, coId, tema.resultadoAprendizaje, contenido]);
          });
        }
      });
    }

    // --- AUTO-AJUSTE FINAL DE COLUMNAS ---
    if(spreadsheet.getSheetByName(hojaConfigNombre)) autoResizeColumns(spreadsheet.getSheetByName(hojaConfigNombre));
    if(spreadsheet.getSheetByName(hojaObjetivosNombre)) autoResizeColumns(spreadsheet.getSheetByName(hojaObjetivosNombre));
    if(spreadsheet.getSheetByName(hojaCompetenciasNombre)) autoResizeColumns(spreadsheet.getSheetByName(hojaCompetenciasNombre));
    if(spreadsheet.getSheetByName(hojaResultadosNombre)) autoResizeColumns(spreadsheet.getSheetByName(hojaResultadosNombre));
    if(spreadsheet.getSheetByName(hojaCriteriosNombre)) autoResizeColumns(spreadsheet.getSheetByName(hojaCriteriosNombre));
    if(spreadsheet.getSheetByName(hojaContenidosNombre)) autoResizeColumns(spreadsheet.getSheetByName(hojaContenidosNombre));
    
    return "¡Datos registrados y fechas actualizadas con éxito!";

  } catch (e) {
    Logger.log(e.stack); // Registra el error completo para una mejor depuración
    return `Error al registrar: ${e.message}`;
  }
}

// 4. TU FUNCIÓN DE AUTO-AJUSTE
function autoResizeColumns(sheet) {
  if (sheet && typeof sheet.getMaxColumns === 'function') {
    const lastColumn = sheet.getMaxColumns();
    for (let i = 1; i <= lastColumn; i++) {
      sheet.autoResizeColumn(i);
    }
  }
}