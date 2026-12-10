/**
 * Registro del funnel del portafolio de Rita Ricaldi.
 * 1) Crea una hoja de cálculo nueva en Google Sheets.
 * 2) Extensiones > Apps Script, pega este código y guarda.
 * 3) Ejecuta la función "configurar" una vez (acepta los permisos).
 * 4) Implementar > Nueva implementación > Aplicación web:
 *    Ejecutar como: Yo · Quién tiene acceso: Cualquier persona.
 * 5) Copia la URL que termina en /exec y pégala en ENDPOINT de index.html.
 */
const AVISAR_POR_CORREO = true; // te escribe cuando llega un contacto calificado

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = (n, cab) => {
    let h = ss.getSheetByName(n) || ss.insertSheet(n);
    if (h.getLastRow() === 0) h.appendRow(cab);
    h.setFrozenRows(1);
    return h;
  };
  hoja('Eventos', ['Fecha', 'Visitante', 'Paso', 'Página', 'Origen']);
  hoja('Contactos', ['Fecha', 'Nombre', 'Correo', 'Institución', 'Tipo', 'Servicio', 'Presupuesto', 'Inicio', 'Descripción', 'Calificado', 'Visitante']);
  const t = ss.getSheetByName('Tablero') || ss.insertSheet('Tablero', 0);
  t.clear();
  t.getRange('A1:D1').setValues([['Paso', 'Visitantes únicos', '% del paso anterior', 'Últimos 30 días']]).setFontWeight('bold');
  const pasos = [['v', 'Visitas'], ['f', 'Iniciaron el formulario'], ['s', 'Enviaron el formulario'], ['q', 'Calificaron'], ['b', 'Abrieron la agenda']];
  pasos.forEach(([k, nombre], i) => {
    const r = i + 2;
    t.getRange(r, 1).setValue(nombre);
    t.getRange(r, 2).setFormula(`=IFERROR(COUNTUNIQUE(FILTER(Eventos!B2:B,Eventos!C2:C="${k}")),0)`);
    t.getRange(r, 3).setFormula(i === 0 ? '=""' : `=IF(B${r - 1}=0,"",B${r}/B${r - 1})`);
    t.getRange(r, 4).setFormula(`=IFERROR(COUNTUNIQUE(FILTER(Eventos!B2:B,Eventos!C2:C="${k}",Eventos!A2:A>=TODAY()-30)),0)`);
  });
  t.getRange('C2:C6').setNumberFormat('0%');
  t.getRange('A8').setValue('De visita a agenda').setFontWeight('bold');
  t.getRange('B8').setFormula('=IF(B2=0,"",B6/B2)').setNumberFormat('0.0%');
  t.getCharts().forEach(c => t.removeChart(c));
  t.insertChart(t.newChart().setChartType(Charts.ChartType.BAR)
    .addRange(t.getRange('A1:B6')).setPosition(10, 1, 0, 0)
    .setOption('title', 'Funnel del portafolio').setOption('legend', { position: 'none' })
    .setOption('colors', ['#0d7680']).build());
  t.setColumnWidth(1, 200);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    // Límite anti-abuso: máximo 120 registros por minuto en total
    const cache = CacheService.getScriptCache();
    const k = 'n' + Math.floor(Date.now() / 60000);
    const n = Number(cache.get(k) || 0) + 1;
    cache.put(k, String(n), 120);
    if (n > 120) return ContentService.createTextOutput('limit');
    const d = JSON.parse(String(e.postData.contents || '{}').slice(0, 5000));
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ahora = new Date();
    const txt = v => String(v == null ? '' : v).slice(0, 1500).replace(/^[=+\-@]/, "'$&");
    if (d.type === 'event' && ['v', 'f', 's', 'q', 'b'].includes(d.stage)) {
      ss.getSheetByName('Eventos').appendRow([ahora, txt(d.vid), d.stage, txt(d.page), txt(d.ref)]);
    } else if (d.type === 'lead') {
      ss.getSheetByName('Contactos').appendRow([ahora, txt(d.nom), txt(d.mail), txt(d.org), txt(d.tipo), txt(d.serv), txt(d.pres), txt(d.plazo), txt(d.desc), d.q ? 'Sí' : 'No', txt(d.vid)]);
      const kd = 'm' + new Date().toDateString();
      const enviados = Number(cache.get(kd) || 0);
      if (AVISAR_POR_CORREO && d.q && enviados < 20) {
        cache.put(kd, String(enviados + 1), 21600);
        MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
          'Nuevo contacto calificado: ' + txt(d.org),
          `${txt(d.nom)} (${txt(d.mail)})\n${txt(d.org)} · ${txt(d.tipo)}\nServicio: ${txt(d.serv)}\nPresupuesto: ${txt(d.pres)}\nInicio: ${txt(d.plazo)}\n\n${txt(d.desc)}`);
      }
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
