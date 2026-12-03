// ===== Backend de la votación (Google Apps Script) =====
// Pegar este código en Extensiones > Apps Script de una Google Sheet nueva.
// Ver LEEME.txt para los pasos.

const HOJA_VOTOS = 'Votos';
const HOJA_RESULTADOS = 'Resultados';
const VOTACION_ABIERTA = true; // poné false para cerrar la votación

// Ejecutalo UNA vez desde el editor (botón ▶ Ejecutar) para crear las hojas.
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA_VOTOS) || ss.insertSheet(HOJA_VOTOS);
  sh.getRange(1, 1, 1, 5).setValues([['Fecha', 'Nombre', 'Apellido', 'Caja', 'Clave (no editar)']]).setFontWeight('bold');
  sh.setFrozenRows(1);
  let rs = ss.getSheetByName(HOJA_RESULTADOS) || ss.insertSheet(HOJA_RESULTADOS);
  rs.getRange('A1').setFormula(
    '=QUERY(' + HOJA_VOTOS + '!D2:D,"select D, count(D) where D is not null group by D order by count(D) desc label D \'Caja\', count(D) \'Votos\'",0)'
  );
  rs.getRange('D1').setValue('Total de votos');
  rs.getRange('D2').setFormula('=COUNTA(' + HOJA_VOTOS + '!D2:D)');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!VOTACION_ABIERTA) return out({ ok: false, error: 'cerrada' });
    const d = JSON.parse(e.postData.contents || '{}');
    const nombre = limpiar(d.nombre), apellido = limpiar(d.apellido), foto = limpiar(d.foto).toUpperCase();
    if (nombre.length < 2 || apellido.length < 2 || !/^[A-Z]{1,3}\d{1,3}$/.test(foto)) {
      return out({ ok: false, error: 'datos' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(HOJA_VOTOS);
    if (!sh) { setup(); sh = ss.getSheetByName(HOJA_VOTOS); }

    const clave = normalizar(nombre + ' ' + apellido);
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const claves = sh.getRange(2, 5, n, 1).getValues().flat();
      if (claves.indexOf(clave) !== -1) return out({ ok: false, error: 'ya_voto' });
    }
    sh.appendRow([new Date(), nombre, apellido, foto, clave]);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: 'servidor' });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ ok: true, estado: 'activo' }); }

function limpiar(s) { return String(s || '').replace(/[<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, 60); }
function normalizar(s) { return s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
