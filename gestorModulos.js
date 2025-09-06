

const DATA_FILE_NAME = "ciclosData.json";

// --- Funciones del Menú y la UI ---

/**
 * Se ejecuta cuando se abre el documento, creando un menú personalizado.
 */

const ciclosFormativosConDetallesIniciales=[
cicloTecnicoGestionAdministrativa,
cicloTPBServiciosAdministrativos,
cicloTecnicoActividadesComerciales
]

/**
 * Abre el diálogo modal principal.
 */
function abrirModalGestor() {
  const html = HtmlService.createHtmlOutputFromFile('modalGestorModulos')
      .setWidth(1200)
      .setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'Gestor de Módulos Formativos');
}


// --- Funciones de Lógica de Datos (Lectura y Escritura en Archivo) ---

/**
 * Obtiene el archivo de datos de Google Drive.
 * Si no existe, lo crea con los datos iniciales.
 * @returns {File} El objeto File de Google Drive.
 */
function obtenerArchivoDeDatos() {
  const files = DriveApp.getFilesByName(DATA_FILE_NAME);
  if (files.hasNext()) {
    return files.next();
  } else {
    // Si el archivo no existe, lo creamos con los datos iniciales
    const contenidoInicial = JSON.stringify(ciclosFormativosConDetallesIniciales, null, 2);
    return DriveApp.createFile(DATA_FILE_NAME, contenidoInicial, MimeType.PLAIN_TEXT);
  }
}

/**
 * Lee los datos desde el archivo JSON en Google Drive.
 * @returns {Array} El array de objetos con los datos de los ciclos.
 */
function obtenerDatosDeCiclos() {
  try {
    const file = obtenerArchivoDeDatos();
    const content = file.getBlob().getDataAsString();
    return JSON.parse(content);
  } catch (e) {
    Logger.log('Error al leer o parsear el archivo de datos: ' + e.toString());
    // Devolvemos un array vacío en caso de error para no romper la UI
    return [];
  }
}

/**
 * Guarda el array de datos actualizado en el archivo JSON en Google Drive.
 * @param {Array} datos El array completo y actualizado de los ciclos.
 */
function guardarDatosEnCiclos(datos) {
  try {
    const file = obtenerArchivoDeDatos();
    const contenidoActualizado = JSON.stringify(datos, null, 2); // El '2' es para que el JSON se guarde con formato legible
    file.setContent(contenidoActualizado);
    return true; // Éxito
  } catch (e) {
    Logger.log('Error al guardar los datos: ' + e.toString());
    return false; // Fracaso
  }
}

// --- Funciones CRUD para ser llamadas desde el cliente (HTML) ---

/**
 * Actualiza los datos (añade, edita o elimina un módulo).
 * Esta función única centraliza la lógica de lectura/escritura del archivo.
 * @param {string} accion - Puede ser 'add', 'edit', o 'delete'.
 * @param {number} cycleIndex - El índice del ciclo a modificar.
 * @param {number} moduleIndex - El índice del módulo a modificar o eliminar. Relevante para 'edit' y 'delete'.
 * @param {Object} moduleData - Los datos del módulo. Relevante para 'add' y 'edit'.
 * @returns {Array} El array de datos completamente actualizado después de la operación.
 */
function actualizarModulo(accion, cycleIndex, moduleIndex, moduleData) {
  const datosActuales = obtenerDatosDeCiclos();

  // Validaciones básicas
  if (!datosActuales[cycleIndex]) {
    throw new Error('Índice de ciclo no válido.');
  }

  switch (accion) {
    case 'add':
      datosActuales[cycleIndex].modulos.push(moduleData);
      break;
    case 'edit':
      if (datosActuales[cycleIndex].modulos[moduleIndex] === undefined) {
        throw new Error('Índice de módulo no válido para editar.');
      }
      datosActuales[cycleIndex].modulos[moduleIndex] = moduleData;
      break;
    case 'delete':
       if (datosActuales[cycleIndex].modulos[moduleIndex] === undefined) {
        throw new Error('Índice de módulo no válido para eliminar.');
      }
      datosActuales[cycleIndex].modulos.splice(moduleIndex, 1);
      break;
    default:
      throw new Error('Acción no reconocida.');
  }

  // Guardar los cambios en el archivo
  guardarDatosEnCiclos(datosActuales);

  // Devolver los datos actualizados para que la UI se refresque
  return datosActuales;
}