const SHEET_NAME = 'ACTIVIDADES'

function doGet(e) {
  const action = e.parameter.action
  if (action === 'get') {
    return getActividades()
  }
  return ContentService.createTextOutput('Invalid action')
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents)
  return saveActividad(data)
}

function getActividades() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME)
  const rows = sheet.getDataRange().getValues()
  const headers = rows[0]
  const data = rows.slice(1).map(row => ({
    codigo: row[0],
    nombre: row[1],
    descripcion: row[2],
  }))
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function saveActividad(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME)
  const rows = sheet.getDataRange().getValues()

  const index = rows.findIndex((row, i) => i > 0 && row[0] === data.codigo)
  if (index > 0) {
    sheet
      .getRange(index + 1, 1, 1, 3)
      .setValues([[data.codigo, data.nombre, data.descripcion]])
  } else {
    sheet.appendRow([data.codigo, data.nombre, data.descripcion])
  }

  return ContentService.createTextOutput('OK')
}
