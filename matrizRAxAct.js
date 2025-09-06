function mostrarMatrizRAActividades() {
  const html = HtmlService.createHtmlOutputFromFile('MatrizRAActividades')
    .setWidth(1500)
    .setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(html, 'Matriz RA vs Actividades');
}

function obtenerMatrizRA() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const actTab = ss.getSheetByName('ACTIVIDADES');
  const resTab = ss.getSheetByName('RESULTADOS');
  if (!actTab || !resTab) throw new Error("Faltan las hojas requeridas.");

  const [header, ...rows] = actTab.getDataRange().getValues();
  const idxCod   = header.indexOf('Código');
  const idxNom   = header.indexOf('Nombre');
  const idxPeso  = header.indexOf('Distribución Peso');
  const idxHoras = header.indexOf('Horas Criterio');

  const actividadesMap = {};
  const raSet          = new Set();
  const raActCESum     = {};
  const raActCEWeight  = {};
  const raActList      = {};
  const raHoras        = {};
  let   totalHoras     = 0;

  rows.forEach(r => {
    const cod = (r[idxCod] || '').toString().trim();
    const nom = (r[idxNom] || '').toString().trim();
    if (!cod || !nom) return;
    actividadesMap[cod] = nom;

    /* CE:peso */
    const cePesoMap = {};
    (r[idxPeso] || '').toString().split(',').forEach(p => {
      const [ce,w] = p.split(':').map(s=>s.trim());
      if (ce&&w) cePesoMap[ce]=parseFloat(w);
    });
    /* CE:horas (si está vacío usamos peso) */
    const ceHorasMap = {};
    ( (r[idxHoras] || r[idxPeso]) || '').toString().split(',').forEach(p=>{
      const [ce,h] = p.split(':').map(s=>s.trim());
      if (ce&&h) ceHorasMap[ce]=parseFloat(h);
    });

    Object.keys(cePesoMap).forEach(ce=>{
      const m = ce.match(/CE(\d+)/i);
      if(!m) return;
      const ra = `RA_${m[1]}`;   // RA_1, RA_2 ...
      raSet.add(ra);

      const peso  = cePesoMap[ce]  ||0;
      const horas = ceHorasMap[ce] ||0;

      const keyRAC = `${ra}||${cod}||${ce}`;
      const keyRC  = `${ra}||${ce}`;
      const keyRA  = `${ra}||${cod}`;

      raActCEWeight[keyRAC] = (raActCEWeight[keyRAC]||0) + peso;
      raActCESum[keyRC]     = (raActCESum[keyRC]||0) + peso;

      raActList[keyRA] = raActList[keyRA] || new Set();
      raActList[keyRA].add(ce);

      raHoras[ra] = (raHoras[ra]||0)+horas;
      totalHoras += horas;
    });
  });

  const raActCEPercent = {};
  Object.keys(raActCEWeight).forEach(k=>{
    const [ra,,ce] = k.split('||');
    const total = raActCESum[`${ra}||${ce}`]||1;
    raActCEPercent[k] = Math.round((raActCEWeight[k]/total)*1000)/10;
  });

  const raTooltips = {};
  resTab.getDataRange().getValues().forEach(r=>{
    const rawCode = (r[1] || '').toString().trim(); // CEAC_RA_1
const match = rawCode.match(/RA_\d+/); // extrae RA_1
const c = match ? match[0] : '';
    const d=(r[2]||'').toString().trim();
    if(c) raTooltips[c]=d||'Sin descripción';
  });

  const raPesoGlobal={};
  Object.keys(raHoras).forEach(ra=>{
    raPesoGlobal[ra]=Math.round((raHoras[ra]/totalHoras)*1000)/10;
  });

  return {
    actividades      : Object.keys(actividadesMap),
    actividadesMap,
    ra               : Array.from(raSet).sort(),
    raTooltips,
    raActList        : Object.fromEntries(
                         Object.entries(raActList).map(([k,s])=>[k,Array.from(s)])
                       ),
    raActCEPercent,
    raPesoGlobal
  };
}
