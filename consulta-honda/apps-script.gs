/**
 * Consulta ciudadana Honda → Hoja de Google
 *
 * DÓNDE VA: en un proyecto de Apps Script de la cuenta dueña de la hoja
 *   "Consulta ciudadana Honda – Respuestas (PRIVADO)".
 * PUBLICAR: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 *
 * Qué hace: recibe cada respuesta de la página y la guarda en la pestaña "Respuestas".
 *   - Nunca guarda dos veces el mismo envío (usa el ID de cada respuesta).
 *   - Si la cédula ya había respondido, guarda la fila y la marca como "Sí" en "Cédula repetida".
 */
const ID_HOJA = '1TQcD8C_h9iIJVNwKmnVQMarkREN_7a_cMTPXYzVhh0c';
const PESTANA = 'Respuestas';
const COL_CEDULA = 3, COL_ID = 14, COLUMNAS = 14;

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(120000)) return salida({ ok: false, error: 'ocupado' }); // la página reintenta sola
  try {
    const d = JSON.parse(e.postData.contents);
    const id = limpiar(d.id, 40);
    const cedula = String(d.cedula == null ? '' : d.cedula).replace(/\D/g, '').slice(0, 10);
    const celular = String(d.celular == null ? '' : d.celular).replace(/\D/g, '').slice(0, 10);
    const nombre = limpiar(d.nombre, 90);
    if (!id || !nombre || cedula.length < 5 || celular.length !== 10 || d.acepto !== 'Sí') {
      return salida({ ok: false, error: 'datos incompletos' });
    }
    const sh = SpreadsheetApp.openById(ID_HOJA).getSheetByName(PESTANA);
    const ultima = sh.getLastRow();
    let repetida = 'No';
    if (ultima > 1) {
      if (existe(sh, COL_ID, ultima, id)) return salida({ ok: true, repetido: true });
      if (existe(sh, COL_CEDULA, ultima, cedula)) repetida = 'Sí';
    }
    const fila = ultima + 1;
    sh.getRange(fila, COL_CEDULA, 1, 2).setNumberFormat('@'); // cédula y celular como texto
    sh.getRange(fila, 1, 1, COLUMNAS).setValues([[
      new Date(), nombre, cedula, celular, limpiar(d.barrio, 80),
      limpiar(d.p1), limpiar(d.p2), limpiar(d.p3), limpiar(d.p4), limpiar(d.p5), limpiar(d.p6),
      'Sí', repetida, id
    ]]);
    SpreadsheetApp.flush();
    return salida({ ok: true });
  } catch (err) {
    return salida({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Para probar: al abrir la dirección /exec en el navegador debe decir "conectada"
function doGet() {
  return salida({ ok: true, mensaje: 'La consulta está conectada a la hoja.' });
}

function existe(sh, col, ultima, valor) {
  return !!sh.getRange(2, col, ultima - 1, 1).createTextFinder(valor).matchEntireCell(true).findNext();
}

function limpiar(v, max) {
  v = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max || 800);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // evita fórmulas escritas por terceros
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
