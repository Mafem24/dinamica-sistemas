/**
 * Base de datos de resultados para los laboratorios de Dinámica de Sistemas
 * (Experimentos de Sterman y Caso de manufactura).
 *
 * Instalación:
 * 1. Cree una hoja de cálculo nueva en Google Drive.
 * 2. Menú Extensiones > Apps Script. Borre el contenido y pegue todo este archivo. Guarde.
 * 3. Implementar > Nueva implementación > tipo "Aplicación web".
 *      Ejecutar como: Yo.   Quién tiene acceso: Cualquier persona.
 * 4. Autorice los permisos y copie la URL que termina en /exec.
 * 5. Pegue esa URL en CONFIG.ENDPOINT de cada archivo HTML.
 *
 * Una misma hoja sirve para las dos aplicaciones: la columna "app" las distingue.
 * Cada participante ocupa una fila; si vuelve a enviar, su fila se actualiza.
 */
const HOJA = 'datos';

function hoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.appendRow(['fecha', 'app', 'id', 'participante', 'grupo', 'datos_json']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function salida_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Recibe un resultado: { app, id, data }
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (!b || !/^[a-z]{2,6}$/.test(b.app) || !/^[\w-]{1,80}$/.test(b.id)) return salida_({ ok: false, error: 'datos inválidos' });
    const d = b.data || {};
    const json = JSON.stringify(d);
    if (json.length > 45000) return salida_({ ok: false, error: 'registro demasiado grande' });
    const sh = hoja_();
    const n = sh.getLastRow() - 1;
    let fila = -1;
    if (n > 0) {
      const v = sh.getRange(2, 2, n, 2).getValues();
      for (let i = 0; i < v.length; i++) if (v[i][0] === b.app && v[i][1] === b.id) { fila = i + 2; break; }
    }
    // El apóstrofo evita que Hojas de cálculo interprete como fórmula un texto que empiece por "="
    const registro = [new Date(), b.app, b.id, "'" + String(d.alias || '').slice(0, 40), "'" + String(d.grupo || '').slice(0, 30), json];
    if (fila > 0) sh.getRange(fila, 1, 1, 6).setValues([registro]);
    else sh.appendRow(registro);
    return salida_({ ok: true });
  } catch (err) {
    return salida_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Entrega los resultados de una aplicación: ?app=lab o ?app=mc
function doGet(e) {
  const app = (e && e.parameter && e.parameter.app) || '';
  const sh = hoja_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return salida_({ ok: true, rows: [] });
  const v = sh.getRange(2, 1, n, 6).getValues();
  const rows = [];
  v.forEach(r => {
    if (r[1] !== app) return;
    try { rows.push({ id: String(r[2]), data: JSON.parse(r[5]) }); } catch (err) { }
  });
  return salida_({ ok: true, rows: rows });
}
