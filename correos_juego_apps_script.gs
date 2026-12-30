/**
 * D´CASA · Correos del juego (cupón 20%)
 * Pégalo en: Google Sheet > Extensiones > Apps Script.
 * Luego: Implementar > Nueva implementación > App web
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
 * Copia la URL que termina en /exec y pásala para ponerla en la página.
 */
const HOJA = 'Correos';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const correo = String(d.correo || '').trim().toLowerCase();
    if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(correo)) return out('correo inválido');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(HOJA);
    if (!sh) {
      sh = ss.insertSheet(HOJA);
      sh.appendRow(['Fecha', 'Correo', 'Cupón', 'Página', '¿Repetido?', '¿Ya lo usó?']);
      sh.setFrozenRows(1);
    }
    const previos = sh.getLastRow() > 1
      ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().flat()
      : [];
    const repetido = previos.includes(correo) ? 'Sí' : 'No';
    sh.appendRow([new Date(), correo, String(d.cupon || ''), String(d.pagina || ''), repetido, 'No']);
    return out('ok');
  } finally {
    lock.releaseLock();
  }
}

function out(t) {
  return ContentService.createTextOutput(t);
}
