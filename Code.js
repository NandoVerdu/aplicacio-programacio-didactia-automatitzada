// CÓDIGO COMPLETO Y CORREGIDO PARA TU ARCHIVO .GS (VERSIÓN 100% GENÉRICA)

function onOpen() {
  /*SpreadsheetApp.getUi()
    .createMenu("⚙️ Acciones")
    .addItem('Abrir Calculadora de Sesiones', 'showDialog')
    .addItem('Actualizar Horas en CRITERIOS','actualizarHorasPorCriterio')
    .addItem('Matriz Criterios-RA-Actividades','mostrarMatrizRAActividades')
    .addItem("Registrar o Editar Actividad", "mostrarFormularioActividad")
    .addItem("Ordenar Unidades y Actividades", "mostrarOrdenadorDeActividades")
    .addItem("Distribución temporal Actividades", "mostrarDistribuidorTemporal")
    .addItem('Distribución temporal RA-RE-Actividades', 'mostrarDistribuidorEvaluacion')
    .addItem('Diagrama Gantt Evaluación', 'mostrarGanttEvaluacion') 
    .addItem('Generar documento Programación Didáctica', 'generarDocumentoProgramacion')
    .addToUi();*/

     const subMenuInformes = SpreadsheetApp.getUi().createMenu('Informes')
      .addItem('Matriz Criterios-RA-Actividades', 'mostrarMatrizRAActividades')
      .addItem('Distribución temporal RA-RE-Actividades', 'mostrarDistribuidorEvaluacion')
      .addItem('Diagrama Gantt Evaluación', 'mostrarGanttEvaluacion');

  // 2. Ahora, construimos el menú principal y añadimos el submenú en el lugar deseado.
  SpreadsheetApp.getUi()
      .createMenu("⚙️ Acciones")
      .addItem('Abrir Calculadora de Sesiones', 'showDialog')
      .addItem('Actualizar Horas en CRITERIOS', 'actualizarHorasPorCriterio')
      .addItem("Registrar o Editar Actividad Ctrl+Shift+Alt+1", "mostrarFormularioActividad")
      .addItem("Ordenar Unidades y Actividades", "mostrarOrdenadorDeActividades")
      .addItem("Distribución temporal Actividades", "mostrarDistribuidorTemporal")
      .addItem('Generar documento Programación Didáctica', 'generarDocumentoProgramacion')
      .addSeparator()
      .addSubMenu(subMenuInformes) // <-- AQUÍ SE AÑADE EL SUBMENÚ
      
      .addToUi();


   SpreadsheetApp.getUi()
    .createMenu("🛠️ Útiles") 
    //.addItem("Importar RA y CE", "mostrarDialogoParseador")
    .addItem("Menú Inicial","showAdvancedDialog")
    .addItem('Gestor de Módulos', 'abrirModalGestor')
    .addToUi();
}

function mostrarFormularioActividad() {
  const html = HtmlService.createHtmlOutputFromFile("formulario")
    .setWidth(1200)
    .setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, "Formulario de Actividad");
}

/**
 * Obtiene todos los datos necesarios para el formulario de forma dinámica,
 * detectando automáticamente CUALQUIER prefijo del módulo (ej. PROG, IPE1, FeEm).
 */
function obtenerDatos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaCriterios = ss.getSheetByName("CRITERIOS");
  let prefijoModulo = "MODULO"; 

  if (hojaCriterios) {
    const primerCriterioId = hojaCriterios.getRange("B2").getValue(); 
    if (primerCriterioId && typeof primerCriterioId === 'string') {
        const matchPrefijo = primerCriterioId.match(/^(.+?)_(CE|RA|CO)/);
        if (matchPrefijo && matchPrefijo[1]) {
            prefijoModulo = matchPrefijo[1];
            Logger.log(`Prefijo de módulo detectado automáticamente: ${prefijoModulo}`);
        } else {
            Logger.log(`No se pudo detectar un prefijo válido en "${primerCriterioId}". Se usará el valor por defecto: "${prefijoModulo}"`);
        }
    }
  }

  const hojaActividades = ss.getSheetByName("ACTIVIDADES");
  const actividades = hojaActividades.getRange("A2:B" + hojaActividades.getLastRow()).getValues().filter(r => r[0]).map(([codigo, nombre]) => ({ codigo, nombre }));
  const resultados = ss.getSheetByName("RESULTADOS").getRange("B2:C").getValues().filter(r => r[0]);
  const criteriosRaw = hojaCriterios.getRange("B2:D" + hojaCriterios.getLastRow()).getValues().filter(r => r[0]);
  const regexCriterios = new RegExp(`${prefijoModulo}_CE(\\d+)`);
  const criterios = criteriosRaw.map(([id, , desc]) => {
    const match = id.match(regexCriterios);
    return { id, descripcion: desc, ra: match ? `${prefijoModulo}_RA_${match[1]}` : "" };
  });
  const contenidosRaw = ss.getSheetByName("CONTENIDOS").getRange("B2:D").getValues().filter(r => r[0]);
  const regexContenidos = new RegExp(`${prefijoModulo}_CO(\\d+)`);
  const contenidos = contenidosRaw.map(([id, , desc]) => {
    const match = id.match(regexContenidos);
    return { id, descripcion: desc, ra: match ? `${prefijoModulo}_RA_${match[1]}` : "" };
  });
  const leerOpcionesDeHoja = (nombreHoja) => {
    const hoja = ss.getSheetByName(nombreHoja);
    return hoja ? hoja.getRange("A2:A").getValues().flat().filter(String) : [];
  };
  const metodologias = leerOpcionesDeHoja("METODOLOGIA");
  const agrupamientos = leerOpcionesDeHoja("AGRUPAMIENTOS");
  const instrumentos = leerOpcionesDeHoja("HERRAMIENTAS EVALUACIÓN");
  const herramientas = leerOpcionesDeHoja("TIC");

  return { 
    prefijoModulo,
    actividades, 
    resultados, 
    criterios, 
    contenidos, 
    metodologias,
    agrupamientos,
    instrumentos,
    herramientas
  };
}


function cargarActividadPorCodigo(codigo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("ACTIVIDADES");
  const data = hoja.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === codigo) {
      const criteriosIds = data[i][7] ? data[i][7].split(",").map(s => s.trim()) : [];
      const criteriosPesos = data[i][8] ? Object.fromEntries(data[i][8].split(",").map(s => {
        const [id, peso] = s.trim().split(":");
        return [id, peso];
      })) : {};
      const criterios = criteriosIds.map(id => ({ id, peso: criteriosPesos[id] || "0.00" }));

      return {
        fila: i + 1,
        codigo: data[i][0],
        nombre: data[i][1],
        descripcion: data[i][2],
        duracion: data[i][3],
        unidad: data[i][5],
        resultados: data[i][6] ? data[i][6].split(",").map(s => s.trim()) : [],
        criterios,
        contenidos: data[i][10] ? data[i][10].split(",").map(s => s.trim()) : [],
        periodo: data[i][11],
        metodologia: data[i][14]?.split(",").map(s => s.trim()) || [],
        agrupamientos: data[i][15]?.split(",").map(s => s.trim()) || [],
        herramientas: data[i][16]?.split(",").map(s => s.trim()) || [],
        instrumentos: data[i][17]?.split(",").map(s => s.trim()) || []
      };
    }
  }
  return null;
}

function guardarActividad(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("ACTIVIDADES");

  let fila = data.fila || null;

  if (!fila) {
    const codigos = hoja.getRange("A2:A" + hoja.getLastRow()).getValues().flat();
    const index = codigos.indexOf(data.codigo);
    fila = index !== -1 ? index + 2 : hoja.getLastRow() + 1;
  }

  hoja.getRange(fila, 1).setValue(data.codigo);
  hoja.getRange(fila, 2).setValue(data.nombre);
  hoja.getRange(fila, 3).setValue(data.descripcion);
  hoja.getRange(fila, 4).setValue(data.duracion);
  hoja.getRange(fila, 6).setValue(data.unidad);
  hoja.getRange(fila, 7).setValue(data.resultados.join(", "));
  hoja.getRange(fila, 8).setValue(data.criterios.map(c => c.id).join(", "));
  hoja.getRange(fila, 9).setValue(data.criterios.map(c => `${c.id}:${c.peso}`).join(", "));
  hoja.getRange(fila, 11).setValue(data.contenidos.join(", "));
  hoja.getRange(fila, 12).setValue(data.periodo);
  hoja.getRange(fila, 15).setValue(data.metodologia.join(", "));
  hoja.getRange(fila, 16).setValue(data.agrupamientos.join(", "));
  hoja.getRange(fila, 17).setValue(data.herramientas.join(", "));
  hoja.getRange(fila, 18).setValue(data.instrumentos.join(", "));

  // Asegúrate de que esta función exista en tu script o coméntala si no la usas.
  // actualizarHorasPorCriterio();
 rellenadoUD();
  return "Actividad guardada correctamente.";
}