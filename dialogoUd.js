function mostrarDialogoUD() {
  const html = HtmlService.createHtmlOutputFromFile('UDSelector')
    .setWidth(900)
    .setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(html, 'Unidades Didácticas');
}

function obtenerUnidadesDidacticas() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('UD');
  const datos = hoja.getDataRange().getValues();
  const [_, ...filas] = datos;

  return filas.map(fila => ({
    id: fila[0],
    nombre: fila[1],
    datos: {
      'RA': fila[3], // string tipo: "CEAC_RA_1, CEAC_RA_3"
      'CE': fila[4],
      'Contenidos': fila[5],
      'Duración': fila[6],
      'Actividades': fila[7],
    }
  }));
}

function obtenerTooltipsRA() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('RESULTADOS');
  const datos = hoja.getDataRange().getValues();
  const mapa = {};
  datos.forEach(fila => {
    const codigo = fila[1];  // columna B
    const descripcion = fila[2]; // columna C
    if (codigo) mapa[codigo.trim()] = descripcion;
  });
  return mapa;
}
