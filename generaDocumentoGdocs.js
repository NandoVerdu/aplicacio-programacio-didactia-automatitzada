function generarDocumentoProgramacion() {
SpreadsheetApp.getUi().alert('Iniciando la generación del documento... Este proceso puede tardar un poco.');
try {
const ID_PLANTILLA = '1j5UZdsA3q4KHielvowf5mQ-bblel0R_Id60Ug9Bqnxk';
const ID_CARPETA_DESTINO = '1ztEWdO0FeZ7_ZwYhG6RAdW0B5c-gw2nF';

const ss = SpreadsheetApp.getActiveSpreadsheet();

// --- 1. LECTURA DE DATOS ---
const hojaConfig = ss.getSheetByName('CONFIGURACIÓN');
const hojaActividades = ss.getSheetByName('ACTIVIDADES');
const hojaMetodologias = ss.getSheetByName('METODOLOGIA');
const hojaTIC = ss.getSheetByName('TIC');
const hojaEvaluacion = ss.getSheetByName('HERRAMIENTAS EVALUACIÓN');
const hojaObjetivos = ss.getSheetByName('OBJETIVOS');
const hojaCompetencias = ss.getSheetByName('COMPETENCIAS');

if (!hojaConfig || !hojaActividades || !hojaObjetivos || !hojaCompetencias) {
  throw new Error("Asegúrate de que existen, como mínimo, las hojas: CONFIGURACIÓN, ACTIVIDADES, OBJETIVOS y COMPETENCIAS.");
}

const anioInicio = parseInt(hojaConfig.getRange("B4").getValue(), 10);
const anioAcademico = !isNaN(anioInicio) ? `${anioInicio}-${anioInicio + 1}` : '';

const datos = {
  ciclo:       hojaConfig.getRange("D3").getValue(),
  familia:     hojaConfig.getRange("D4").getValue(),
  profesor:    hojaConfig.getRange("B7").getValue(),
  codigo:      hojaConfig.getRange("B3").getValue(),
  curso:       hojaConfig.getRange("D2").getValue(),
  horasSemana: hojaConfig.getRange("J2").getValue(),
  horasCurso:  hojaConfig.getRange("B5").getValue(),
  modulo:      hojaConfig.getRange("B1").getValue(),
  año:         anioAcademico
};

const crearMapaDesdeHoja = (hoja) => {
  const mapa = new Map();
  if (!hoja) return mapa;
  const datosHoja = hoja.getRange("A2:B" + hoja.getLastRow()).getValues();
  datosHoja.forEach(fila => {
    if (fila[0]) mapa.set(fila[0].trim(), fila[1] || '');
  });
  return mapa;
};

const mapaMetodologias = crearMapaDesdeHoja(hojaMetodologias);
const mapaRecursos = crearMapaDesdeHoja(hojaTIC);
const mapaEvaluacion = crearMapaDesdeHoja(hojaEvaluacion);
const metodologiasUsadas = [...new Set(hojaActividades.getRange("O2:O").getValues().flat().join(',').split(',').map(m => m.trim()))].filter(Boolean).sort();
const recursosUsados = [...new Set(hojaActividades.getRange("Q2:Q").getValues().flat().join(',').split(',').map(r => r.trim()))].filter(Boolean).sort();
const instrumentosUsados = [...new Set(hojaActividades.getRange("R2:R").getValues().flat().join(',').split(',').map(e => e.trim()))].filter(Boolean).sort();

const leerListaDesdeHoja = (hoja) => {
  if (!hoja) return [];
  return hoja.getRange("A2:B" + hoja.getLastRow()).getValues()
    .filter(fila => fila[0] === true)
    .map(fila => fila[1]);
};

const listaObjetivosSeleccionados = leerListaDesdeHoja(hojaObjetivos);
const listaCompetenciasSeleccionadas = leerListaDesdeHoja(hojaCompetencias);

// --- 2. CREACIÓN DEL DOCUMENTO Y REEMPLAZO GLOBAL ---
const carpetaDestino = DriveApp.getFolderById(ID_CARPETA_DESTINO);
const plantilla = DriveApp.getFileById(ID_PLANTILLA);
const nombreNuevoDocumento = `Programación ${datos.codigo} - ${datos.curso} - ${new Date().getFullYear()}`;
const nuevoDocumento = plantilla.makeCopy(nombreNuevoDocumento, carpetaDestino);
const doc = DocumentApp.openById(nuevoDocumento.getId());

const body = doc.getBody();
const header = doc.getHeader();
const footer = doc.getFooter();

for (const campo in datos) {
  const valor = datos[campo] || '';
  body.replaceText(`<<${campo}>>`, valor);
  if (header) header.replaceText(`<<${campo}>>`, valor);
  if (footer) footer.replaceText(`<<${campo}>>`, valor);
}

// --- DOS FUNCIONES ESPECIALIZADAS ---
const reemplazarConParrafos = (marcador, tituloSeccion, listaParrafos, textoVacio) => {
    const elementoMarcador = body.findText(marcador);
    if (!elementoMarcador) return;
    
    const parrafoMarcador = elementoMarcador.getElement().getParent().asParagraph();
    const indice = body.getChildIndex(parrafoMarcador);
    
    const estiloBase = parrafoMarcador.getAttributes();
    
    parrafoMarcador.clear().appendText(tituloSeccion);
    
    if (listaParrafos.length > 0) {
        const estiloParrafo = { ...estiloBase };
        delete estiloParrafo[DocumentApp.Attribute.BOLD];

        listaParrafos.slice().reverse().forEach(texto => {
            const p = body.insertParagraph(indice + 1, texto);
            p.setAttributes(estiloParrafo);
            p.setSpacingAfter(6);

            const posPunto = texto.indexOf('.');
            if (posPunto > 0) {
              // --- MODIFICACIÓN: Aplicar negrita, tamaño y color ---
              const textoFormateable = p.editAsText();
              const colorAcento = '#ff7f83';
              const tamanoBase = textoFormateable.getFontSize() || 11; // Obtiene el tamaño actual o usa 11 por defecto

              // Aplica todos los formatos a la sección de la numeración
              textoFormateable.setBold(0, posPunto, true);
              textoFormateable.setFontSize(0, posPunto, tamanoBase + 1);
              textoFormateable.setForegroundColor(0, posPunto, colorAcento);
            }
        });
    } else {
        body.insertParagraph(indice + 1, textoVacio);
    }
};

const reemplazarConListaDeViñetas = (marcador, tituloSeccion, listaItems, mapaDatos, textoVacio) => {
    const elementoMarcador = body.findText(marcador);
    if (!elementoMarcador) return;
    const parrafoMarcador = elementoMarcador.getElement().getParent().asParagraph();
    const indice = body.getChildIndex(parrafoMarcador);
    parrafoMarcador.clear().appendText(tituloSeccion);
    if (listaItems.length > 0) {
        const estiloParrafoLista = {
          [DocumentApp.Attribute.INDENT_FIRST_LINE]: 18, 
          [DocumentApp.Attribute.INDENT_START]: 36,      
          [DocumentApp.Attribute.SPACING_AFTER]: 8,
        };
        listaItems.slice().reverse().forEach(nombreItem => {
            const itemLista = body.insertListItem(indice + 1, "");
            itemLista.setAttributes(estiloParrafoLista);
            itemLista.setGlyphType(DocumentApp.GlyphType.BULLET);
            itemLista.appendText(nombreItem).setBold(true).setForegroundColor('#ff7f83');
            
            const descripcion = mapaDatos.get(nombreItem) || "";
            if (descripcion) {
                itemLista.appendText(`: ${descripcion}`).setBold(false).setForegroundColor('#000000');
            }
        });
    } else {
        body.insertParagraph(indice + 1, textoVacio);
    }
};

// --- 3. REEMPLAZO DE MARCADORES CON LAS FUNCIONES CORRECTAS ---
reemplazarConParrafos('<<competencias>>', 'Competencias', listaCompetenciasSeleccionadas, "No se han seleccionado competencias para este módulo.");
reemplazarConParrafos('<<objetivos>>', 'Objetivos del Módulo', listaObjetivosSeleccionados, "No se han seleccionado objetivos para este módulo.");
reemplazarConListaDeViñetas('<<metodologia>>', 'Metodología', metodologiasUsadas, mapaMetodologias, "No se han especificado metodologías.");
reemplazarConListaDeViñetas('<<evaluacion>>', 'Instrumentos de Evaluación', instrumentosUsados, mapaEvaluacion, "No se han especificado instrumentos de evaluación.");
reemplazarConListaDeViñetas('<<recursos>>', 'Recursos', recursosUsados, mapaRecursos, "No se han especificado recursos TIC.");

// --- 4. GENERACIÓN DE LA TABLA DE DISTRIBUCIÓN (CÓDIGO COMPLETO RESTAURADO) ---
const marcadorTabla = body.findText('<<tabla>>');
if (marcadorTabla) {
  let parrafoDelMarcador = marcadorTabla.getElement().getParent();
  while (parrafoDelMarcador.getType() !== DocumentApp.ElementType.PARAGRAPH) {
    parrafoDelMarcador = parrafoDelMarcador.getParent();
  }
  const indiceTabla = body.getChildIndex(parrafoDelMarcador);
  body.removeChild(parrafoDelMarcador);

  const datosTabla = (typeof obtenerDatosTablaDistribucion === 'function') ? obtenerDatosTablaDistribucion() : [];

  if (datosTabla.length > 0) {
    const filasParaLaTabla = [['Mes', 'Semana', 'Sesiones', 'Actividades Distribuidas']];
    datosTabla.forEach(filaDatos => {
      filasParaLaTabla.push([
        filaDatos.mes,
        filaDatos.semana,
        filaDatos.sesiones.toString(),
        filaDatos.actividades.join('\n')
      ]);
    });
    
    const tablaDeDocs = body.insertTable(indiceTabla, filasParaLaTabla);
    
    const colorPrincipal = '#0001c4';
    const colorAcento = '#ff7f83';
    const colorTexto = '#434343';
    const colorFilaAlterna = '#f4f4f4';
    
    for (let rowIndex = 0; rowIndex < tablaDeDocs.getNumRows(); rowIndex++) {
      const fila = tablaDeDocs.getRow(rowIndex);
      
      if (rowIndex === 0) { 
        for (let i = 0; i < fila.getNumCells(); i++) {
          const celda = fila.getCell(i);
          celda.setBackgroundColor(colorPrincipal);
          const parrafo = celda.getChild(0).asParagraph();
          parrafo.editAsText().setForegroundColor('#FFFFFF');
          parrafo.setBold(true);
        }
      } else { 
        const esFilaImpar = ((rowIndex - 1) % 2 !== 0);
        const estiloBase = { [DocumentApp.Attribute.BOLD]: false, [DocumentApp.Attribute.FONT_SIZE]: 9, [DocumentApp.Attribute.FOREGROUND_COLOR]: colorTexto };
        const estiloMes = { ...estiloBase, [DocumentApp.Attribute.BOLD]: true };
        const estiloUD = { [DocumentApp.Attribute.BOLD]: true, [DocumentApp.Attribute.FONT_SIZE]: 9, [DocumentApp.Attribute.FOREGROUND_COLOR]: colorAcento };
        
        if (esFilaImpar) {
          fila.setBackgroundColor(colorFilaAlterna);
        }
        
        fila.getCell(0).getChild(0).asParagraph().setAttributes(estiloMes);
        fila.getCell(1).getChild(0).asParagraph().setAttributes(estiloBase);
        fila.getCell(2).getChild(0).asParagraph().setAttributes(estiloBase);
        
        const celdaActividades = fila.getCell(3);
        const actividadesDeLaFila = datosTabla[rowIndex - 1].actividades;
        celdaActividades.clear();
        actividadesDeLaFila.forEach(textoActividad => {
          const parrafo = celdaActividades.appendParagraph('');
          if (textoActividad.startsWith('UD')) {
            parrafo.appendText(textoActividad).setAttributes(estiloUD);
          } else {
            parrafo.appendText(textoActividad).setAttributes(estiloBase);
          }
        });
      }

      for (let i = 0; i < fila.getNumCells(); i++) {
        const celda = fila.getCell(i);
        celda.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
        celda.setPaddingTop(6).setPaddingBottom(6);
      }
    }
  }
} else {
  Logger.log("Marcador '<<tabla>>' no encontrado en el documento.");
}

doc.saveAndClose();

const urlDocumento = nuevoDocumento.getUrl();
const mensajeExito = `¡Documento generado con éxito!\n\nPuedes acceder a él en el siguiente enlace:\n${urlDocumento}`;
SpreadsheetApp.getUi().alert(mensajeExito);
} catch (e) {
Logger.log(e.toString());
SpreadsheetApp.getUi().alert(`Se ha producido un error: ${e.message}`);
}
}