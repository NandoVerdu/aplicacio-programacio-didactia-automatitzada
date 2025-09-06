

function actualizarHorasPorCriterio() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaActividades = ss.getSheetByName("ACTIVIDADES");
  const hojaCriterios = ss.getSheetByName("CRITERIOS");

  const datosActividades = hojaActividades.getDataRange().getValues();
  const criteriosIDs = hojaCriterios.getRange("B2:B").getValues().flat().filter(id => id);

  hojaCriterios.getRange("E2:F" + (criteriosIDs.length + 1)).clearContent();

  const horasCentro = {};
  const horasEmpresa = {};

  for (let i = 1; i < datosActividades.length; i++) {
    const tipo = datosActividades[i][1]; // Columna B
    const pesosTexto = datosActividades[i][8]; // Columna I

    if (!pesosTexto) continue;

    const pares = pesosTexto.split(",").map(p => p.trim());
    for (const par of pares) {
      const [criterio, horasStrRaw] = par.split(":").map(s => s.trim());
      if (!criterio || !horasStrRaw) continue;

      // Convertimos a número con punto y luego a coma si es válido
      const horas = parseFloat(horasStrRaw.replace(",", "."));
      if (isNaN(horas)) continue;

      if (tipo === "Formación en Empresa") {
        horasEmpresa[criterio] = (horasEmpresa[criterio] || 0) + horas;
      } else {
        horasCentro[criterio] = (horasCentro[criterio] || 0) + horas;
      }
    }
  }

  for (let i = 0; i < criteriosIDs.length; i++) {
    const id = criteriosIDs[i];
    const centro = horasCentro[id] || 0;
    const empresa = horasEmpresa[id] || 0;

    // Convertimos a coma decimal como texto para adaptarse a configuración regional
    const centroText = centro ? centro.toFixed(2).replace(".", ",") : "";
    const empresaText = empresa ? empresa.toFixed(2).replace(".", ",") : "";

    hojaCriterios.getRange(i + 2, 5).setValue(centroText);
    hojaCriterios.getRange(i + 2, 6).setValue(empresaText);
  }
}
