// REEMPLAZA ESTA FUNCIÓN COMPLETA EN TU ARCHIVO .GS

function rellenadoUD() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaActividades = ss.getSheetByName("ACTIVIDADES");
  const hojaUD = ss.getSheetByName("UD");
  const hojaCriterios = ss.getSheetByName("CRITERIOS");

  if (!hojaActividades || !hojaUD || !hojaCriterios) {
    throw new Error("Faltan las hojas ACTIVIDADES, UD o CRITERIOS");
  }

  // --- 1. LECTURA Y CÁLCULO DE DATOS (Sin cambios) ---
  const datosActividades = hojaActividades.getRange("A2:R" + hojaActividades.getLastRow()).getValues();
  
  // Obtener unidades únicas ordenadas
  const unidadesUnicas = [...new Set(
    datosActividades.map(f => parseInt(f[5])).filter(n => !isNaN(n))
  )].sort((a, b) => a - b);

  // --- 2. LIMPIEZA SEGURA DE DATOS ANTIGUOS ---
  // Se protege la fila de encabezados y las columnas B y C.

  const lastRow = hojaUD.getLastRow();
  
  // Solo se ejecuta la limpieza si hay datos por debajo del encabezado (fila 1)
  if (lastRow >= 2) {
    const numRowsToClear = lastRow - 1; // Número de filas de datos a limpiar
    
    // Limpia la columna A (Id de UD)
    hojaUD.getRange(2, 1, numRowsToClear, 1).clearContent();

    // Limpia las columnas D hasta H (Resultados, Criterios, Contenidos, Duración, Actividades)
    // Columna D es la 4. H es la 8. Total de columnas a limpiar: 8 - 4 + 1 = 5
    hojaUD.getRange(2, 4, numRowsToClear, 5).clearContent();
  }
  
  // Si no hay unidades nuevas, el proceso termina aquí, dejando la hoja limpia.
  if (unidadesUnicas.length === 0) return;


  // --- 3. ESCRITURA DE LOS NUEVOS DATOS (Lógica principal sin cambios) ---
  
  // Escribir las IDs de las unidades en la columna A de una sola vez (más eficiente)
  hojaUD.getRange(2, 1, unidadesUnicas.length, 1).setValues(unidadesUnicas.map(u => [u]));

  // Recorrer cada unidad para agregar el resto de la información
  for (let i = 0; i < unidadesUnicas.length; i++) {
    const unidad = unidadesUnicas[i];
    const fila = 2 + i; // La fila actual en la hoja "UD"

    // Filtrar actividades por unidad didáctica
    const actividades = datosActividades.filter(actividadFila => parseInt(actividadFila[5]) === unidad);

    // RAs (columna D)
    const raSet = new Set();
    actividades.forEach(actividadFila => {
      const texto = actividadFila[6] || "";
      texto.split(",").map(s => s.trim()).forEach(r => r && raSet.add(r));
    });
    hojaUD.getRange(fila, 4).setValue([...raSet].sort().join(", "));

    // Criterios (columna E)
    const criteriosSet = new Set();
    actividades.forEach(actividadFila => {
      const texto = actividadFila[7] || "";
      texto.split(",").map(s => s.trim()).forEach(c => c && criteriosSet.add(c));
    });
    hojaUD.getRange(fila, 5).setValue([...criteriosSet].sort().join(", "));

    // Contenidos (columna F)
    const contenidosSet = new Set();
    actividades.forEach(actividadFila => {
      const texto = actividadFila[10] || "";
      texto.split(",").map(s => s.trim()).forEach(c => c && contenidosSet.add(c));
    });
    hojaUD.getRange(fila, 6).setValue([...contenidosSet].sort().join(", "));

    // Duración total (columna G)
    const duracionTotal = actividades.reduce((suma, actividadFila) => {
      const valor = parseFloat(String(actividadFila[3]).replace(",", "."));
      return isNaN(valor) ? suma : suma + valor;
    }, 0);
    hojaUD.getRange(fila, 7).setValue(duracionTotal);

    // Códigos de actividad (columna H)
    const codigos = actividades.map(actividadFila => actividadFila[0]).filter(Boolean).sort();
    hojaUD.getRange(fila, 8).setValue(codigos.join(", "));
  }
}