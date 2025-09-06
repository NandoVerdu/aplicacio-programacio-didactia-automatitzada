function mostrarOrdenadorDeActividades() {
  const html = HtmlService.createHtmlOutputFromFile('ordenador')
    .setWidth(800)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'Ordenar Actividades por UD');
}

function obtenerOrdenUDActividades() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaActividades = ss.getSheetByName('ACTIVIDADES');
  const hojaUD = ss.getSheetByName('UD');
  const hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');

  const datosActividades = hojaActividades.getRange(2, 1, hojaActividades.getLastRow() - 1, 6).getValues();
  const datosUD = hojaUD.getRange(2, 1, hojaUD.getLastRow() - 1, 2).getValues();

  // Mapa de ID de unidad didáctica a título
  const mapaUD = Object.fromEntries(datosUD.map(([id, nombre]) => [id.toString(), nombre || ""]));

  const mapaActividades = {}; // { codigoActividad: { nombre, unidad } }
  datosActividades.forEach(([codigo, nombre, , , , unidad]) => {
    if (!codigo || !unidad) return;
    mapaActividades[codigo] = { nombre, unidad: unidad.toString() };
  });

  const resultado = [];

  if (hojaTemp && hojaTemp.getLastRow() > 1) {
    const tempData = hojaTemp.getRange(2, 1, hojaTemp.getLastRow() - 1, 2).getValues();

    const udMap = new Map();

    tempData.forEach(([unidad, codigo]) => {
      if (!udMap.has(unidad)) udMap.set(unidad, []);
      udMap.get(unidad).push({
        codigo,
        nombre: mapaActividades[codigo] ? mapaActividades[codigo].nombre : ''
      });
    });

    for (const [unidad, actividades] of udMap.entries()) {
      resultado.push({
        id: unidad,
        titulo: mapaUD[unidad] || '',
        actividades
      });
    }
  } else {
    // Si no hay TEMPORALIZACIÓN, crear estructura desde ACTIVIDADES
    const porUnidad = {};
    datosActividades.forEach(([codigo, nombre, , , , unidad]) => {
      const id = unidad.toString();
      if (!porUnidad[id]) porUnidad[id] = [];
      porUnidad[id].push({ codigo, nombre });
    });

    const ordenUnidades = Object.keys(porUnidad).sort((a, b) => parseInt(a) - parseInt(b));
    ordenUnidades.forEach(id => {
      resultado.push({
        id,
        titulo: mapaUD[id] || '',
        actividades: porUnidad[id]
      });
    });
  }

  return resultado;
}


/**
 * Guarda el orden de actividades por unidad en la hoja TEMPORALIZACIÓN.
 * @param {Array} datos - Array de objetos { unidad: string, actividades: string[] }
 */
function guardarOrdenTemporalizacion(datos) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hojaTemp = ss.getSheetByName('TEMPORALIZACIÓN');

  if (!hojaTemp) {
    hojaTemp = ss.insertSheet('TEMPORALIZACIÓN');
    hojaTemp.appendRow(['Unidad Didáctica', 'Actividad']);
  } else {
    const lastRow = hojaTemp.getLastRow();
    if (lastRow > 1) hojaTemp.getRange(2, 1, lastRow - 1, 2).clearContent();
  }

  const filas = [];

  datos.forEach(({ unidad, actividades }) => {
    actividades.forEach(codigo => {
      filas.push([unidad, codigo]);
    });
  });

  if (filas.length > 0) {
    hojaTemp.getRange(2, 1, filas.length, 2).setValues(filas);
  }

  return 'Orden guardado correctamente.';
}