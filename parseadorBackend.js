// AÑADE ESTAS DOS FUNCIONES A TU ARCHIVO .GS

/**
 * Muestra el diálogo modal para parsear la legislación.
 * Puedes añadir un item de menú para llamarla.
 */
function mostrarDialogoParseador() {
  const html = HtmlService.createHtmlOutputFromFile('Parseador')
    .setWidth(800)
    .setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(html, 'Importar desde Legislación');
}

function procesarTextoLegislativo(nombreModulo, textoCompleto) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaResultados = ss.getSheetByName("RESULTADOS");
    const hojaCriterios = ss.getSheetByName("CRITERIOS");
    const hojaContenidos = ss.getSheetByName("CONTENIDOS");

    if (!hojaResultados || !hojaCriterios || !hojaContenidos) {
      throw new Error("Asegúrate de que existen las hojas 'RESULTADOS', 'CRITERIOS' y 'CONTENIDOS'.");
    }

    const lineas = textoCompleto.split('\n').filter(linea => linea.trim() !== '');
    
    // --- PASO 1: EXTRAER TODOS LOS RAs y CEs (Sin cambios) ---
    
    const regexRA = /^(\d+)\.\s+(.*)/; 
    const regexCE = /^\s*([a-z])\)[.:\s]*(.*)/i;
    
    const resultadosParaHoja = [];
    const criteriosParaHoja = [];
    let currentRaNumber = null;
    let currentRaText = null;

    for (const linea of lineas) {
      const matchRA = linea.match(regexRA);
      if (matchRA) {
        currentRaNumber = matchRA[1];
        currentRaText = matchRA[2].trim();
        const codigoRA = `${nombreModulo.toUpperCase()}_RA_${currentRaNumber}`;
        resultadosParaHoja.push([codigoRA, currentRaText]);
        continue;
      }

      const matchCE = linea.match(regexCE);
      if (matchCE && currentRaNumber) {
        const letraCE = matchCE[1];
        const textoCE = matchCE[2].trim();
        const codigoCE = `${nombreModulo.toUpperCase()}_CE${currentRaNumber}${letraCE.toUpperCase()}`;
        criteriosParaHoja.push([codigoCE, currentRaText, textoCE]);
      }
    }

    if (resultadosParaHoja.length === 0) {
      throw new Error("No se encontraron Resultados de Aprendizaje con el formato esperado (ej: '1. texto...').");
    }
    
    // --- PASO 2: EXTRAER LOS CONTENIDOS (LÓGICA CORREGIDA) ---

    const contenidosParaHoja = [];
    const inicioContenidosIndex = lineas.findIndex(l => l.trim().toLowerCase() === 'contenidos básicos');

    if (inicioContenidosIndex !== -1) {
      // --- CORRECCIÓN CRÍTICA: La expresión regular ahora acepta ambos tipos de guion ---
      const regexContentItem = /^\s*[-–]\s+(.*)/;
      
      let contentRaIndex = -1;
      let contentItemCounter = 0;

      for (let i = inicioContenidosIndex + 1; i < lineas.length; i++) {
        const linea = lineas[i].trim();
        
        const matchContentItem = linea.match(regexContentItem);
        
        if (matchContentItem) {
          // Si es un ítem de contenido (empieza con "-" o "–")
          if (contentRaIndex < resultadosParaHoja.length && contentRaIndex > -1) {
            const textoContenido = matchContentItem[1].trim();
            
            const raAsociado = resultadosParaHoja[contentRaIndex];
            const numeroRAAsociado = raAsociado[0].split('_RA_')[1];
            const textoRAAsociado = raAsociado[1];
            
            const letraContenido = String.fromCharCode(97 + contentItemCounter);
            const codigoCO = `${nombreModulo.toUpperCase()}_CO${numeroRAAsociado}${letraContenido.toUpperCase()}`;
            
            contenidosParaHoja.push([codigoCO, textoRAAsociado, textoContenido]);
            contentItemCounter++;
          }
        } else if (linea.endsWith(':')) {
          // Si NO es un ítem pero termina en ':', es un encabezado de bloque.
          contentRaIndex++;
          contentItemCounter = 0;
        }
      }
    }

    // --- PASO 3: RELLENAR LAS HOJAS (Sin cambios) ---

    if (hojaResultados.getLastRow() > 1) hojaResultados.getRange("B2:C" + hojaResultados.getMaxRows()).clearContent();
    if (hojaCriterios.getLastRow() > 1) hojaCriterios.getRange("B2:D" + hojaCriterios.getMaxRows()).clearContent();
    if (hojaContenidos.getLastRow() > 1) hojaContenidos.getRange("B2:D" + hojaContenidos.getMaxRows()).clearContent();

    if (resultadosParaHoja.length > 0) hojaResultados.getRange(2, 2, resultadosParaHoja.length, 2).setValues(resultadosParaHoja);
    if (criteriosParaHoja.length > 0) hojaCriterios.getRange(2, 2, criteriosParaHoja.length, 3).setValues(criteriosParaHoja);
    if (contenidosParaHoja.length > 0) hojaContenidos.getRange(2, 2, contenidosParaHoja.length, 3).setValues(contenidosParaHoja);

    return `Se han procesado:<br>
            - <b>${resultadosParaHoja.length}</b> Resultados de Aprendizaje.<br>
            - <b>${criteriosParaHoja.length}</b> Criterios de Evaluación.<br>
            - <b>${contenidosParaHoja.length}</b> Contenidos.`;

  } catch (error) {
    Logger.log(error);
    throw new Error(error.message);
  }
}