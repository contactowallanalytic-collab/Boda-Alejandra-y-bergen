// Script para la hoja de Google de confirmaciones de la boda.
// Pegar en: Hoja de Google > Extensiones > Apps Script.

// Email al que avisar con cada respuesta (déjalo vacío '' si no quieres avisos)
const AVISAR_A = '';

const COLUMNAS = ['Fecha', 'Nombre', 'Asiste', 'Acompañantes', 'Autobús', 'Alergias/dieta', 'Canción', 'Mensaje'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (hoja.getLastRow() === 0) {
      hoja.appendRow(COLUMNAS);
      hoja.getRange(1, 1, 1, COLUMNAS.length).setFontWeight('bold');
      hoja.setFrozenRows(1);
    }
    const p = e.parameter;
    const fila = [new Date(), p.nombre, p.asiste, Number(p.acompanantes || 0), p.autobus, p.dieta, p.cancion, p.mensaje];
    hoja.appendRow(fila);

    if (AVISAR_A) {
      MailApp.sendEmail(
        AVISAR_A,
        'Boda: ' + p.nombre + (p.asiste === 'Sí' ? ' viene' : ' no viene'),
        COLUMNAS.slice(1).map((c, i) => c + ': ' + (fila[i + 1] || '-')).join('\n')
      );
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
