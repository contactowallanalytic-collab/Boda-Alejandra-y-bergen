// Script para la hoja de Google de confirmaciones de la boda.
// Pegar en: Hoja de Google > Extensiones > Apps Script.

// Contraseña para ver las respuestas en la web (página /respuestas.html).
// Escríbela aquí SOLO en el editor de Apps Script, nunca en el repositorio público.
const CLAVE = '';

// Email al que avisar con cada respuesta (déjalo vacío '' si no quieres avisos)
const AVISAR_A = '';

const COLUMNAS = ['Fecha', 'Nombre', 'Asiste', 'Acompañantes', 'Autobús', 'Alergias/dieta', 'Canción', 'Mensaje'];

function hoja_() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (hoja.getRange(1, 1).getValue() !== 'Fecha') {
    hoja.getRange(1, 1, 1, COLUMNAS.length).setValues([COLUMNAS]).setFontWeight('bold');
    hoja.setFrozenRows(1);
  }
  return hoja;
}

// Primera fila libre (sin nombre) debajo de la cabecera, aunque la hoja tenga filas vacías con formato
function filaLibre_(hoja) {
  const nombres = hoja.getRange(1, 2, Math.max(hoja.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < nombres.length; i++) if (!nombres[i][0]) return i + 1;
  return nombres.length + 1;
}

// Guarda una respuesta del formulario de la web
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = e.parameter;
    const fila = [new Date(), p.nombre, p.asiste, Number(p.acompanantes || 0), p.autobus, p.dieta, p.cancion, p.mensaje];
    const hoja = hoja_();
    hoja.getRange(filaLibre_(hoja), 1, 1, fila.length).setValues([fila]);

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

// Devuelve las respuestas a la página privada /respuestas.html (solo con la contraseña)
function doGet(e) {
  const salida = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
  if (!CLAVE || !e.parameter.clave || e.parameter.clave !== CLAVE) return salida({ ok: false, error: 'clave' });
  const datos = hoja_().getDataRange().getValues();
  const filas = datos.slice(1).filter(f => f[1]).map(f => ({
    fecha: f[0] instanceof Date ? f[0].toISOString() : String(f[0]),
    nombre: String(f[1] || ''), asiste: String(f[2] || ''), acompanantes: Number(f[3] || 0),
    autobus: String(f[4] || ''), dieta: String(f[5] || ''), cancion: String(f[6] || ''), mensaje: String(f[7] || '')
  }));
  return salida({ ok: true, filas: filas });
}
