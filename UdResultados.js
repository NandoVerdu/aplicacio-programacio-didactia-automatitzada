function rellenadoUD() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaActividades = ss.getSheetByName("ACTIVIDADES");
  const hojaUD = ss.getSheetByName("UD");
  const hojaCriterios = ss.getSheetByName("CRITERIOS");

  if (!hojaActividades || !hojaUD || !hojaCriterios) {
    throw new Error("Faltan las hojas ACTIVIDADES, UD o CRITERIOS");
  }

  const datosActividades = hojaActividades.getRange("A2:R" + hojaActividades.getLastRow()).getValues();

  // Obtener unidades únicas ordenadas
  const unidadesUnicas = [...new Set(
    datosActividades.map(f => parseInt(f[5])).filter(n => !isNaN(n))
  )].sort((a, b) => a - b);

  if (unidadesUnicas.length === 0) return;

  // Limpiar columnas A y D:H sin tocar B y C
  hojaUD.getRange("A2:A" + hojaUD.getLastRow()).clearContent();
  hojaUD.getRange("D2:H" + hojaUD.getLastRow()).clearContent();

  // Escribir unidades en columna A
  hojaUD.getRange(2, 1, unidadesUnicas.length, 1).setValues(unidadesUnicas.map(u => [u]));

  for (let i = 0; i < unidadesUnicas.length; i++) {
    const unidad = unidadesUnicas[i];
    const fila = 2 + i;

    // Filtrar actividades por unidad didáctica
    const actividades = datosActividades.filter(fila => parseInt(fila[5]) === unidad);

    // === RAs (columna G = índice 6) → columna D
    const raSet = new Set();
    actividades.forEach(fila => {
      const texto = fila[6] || "";
      texto.split(",").map(s => s.trim()).forEach(r => r && raSet.add(r));
    });
    const raLista = [...raSet].sort();
    hojaUD.getRange(fila, 4).setValue(raLista.join(", ")); // Columna D

    // === Criterios (columna H = índice 7) → columna E (solo códigos)
    const criteriosSet = new Set();
    actividades.forEach(fila => {
      const texto = fila[7] || "";
      texto.split(",").map(s => s.trim()).forEach(c => c && criteriosSet.add(c));
    });
    hojaUD.getRange(fila, 5).setValue(
      [...criteriosSet].sort().join(", ")
    ); // Columna E

    // === Contenidos (columna K = índice 10) → columna F
    const contenidosSet = new Set();
    actividades.forEach(fila => {
      const texto = fila[10] || "";
      texto.split(",").map(s => s.trim()).forEach(c => c && contenidosSet.add(c));
    });
    hojaUD.getRange(fila, 6).setValue([...contenidosSet].sort().join(", ")); // Columna F

    // === Duración total (columna D = índice 3) → columna G
    const duracionTotal = actividades.reduce((suma, fila) => {
      const valor = parseFloat(String(fila[3]).replace(",", "."));
      return isNaN(valor) ? suma : suma + valor;
    }, 0);
    hojaUD.getRange(fila, 7).setValue(duracionTotal); // Columna G

    // === Códigos de actividad (columna A = índice 0) → columna H
    const codigos = actividades.map(fila => fila[0]).filter(Boolean).sort();
    hojaUD.getRange(fila, 8).setValue(codigos.join(", ")); // Columna H
  }
}
