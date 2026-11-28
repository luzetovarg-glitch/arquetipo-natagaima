/**
 * Mesas de trabajo El Espinal (2ª reunión) → Hojas de Google
 *
 * DÓNDE PEGARLO: en la hoja "Mesas de trabajo El Espinal – Resultados (2ª reunión)"
 *   > Extensiones > Apps Script. Borre lo que haya, pegue todo y guarde.
 * PUBLICAR: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 *
 * Qué hace: recibe lo que envía la página de las mesas y lo guarda así:
 *   - Registro de asistencia  → hoja PRIVADA "Asistencia" (otro archivo)
 *   - Opinión individual      → pestaña "Opiniones" (anónima)
 *   - Ficha de la mesa        → pestaña "Fichas_Mesas"
 * Nunca guarda dos veces el mismo envío (usa el ID de cada respuesta).
 */
const ID_ASISTENCIA = '1GDN9XpKMX96tqklHMCdOyRx_S0FLefC1bM6yEVTtgF4'; // archivo privado de asistencia

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ahora = new Date();
    const id = limpiar(d.id);

    if (d.tipo === 'asistencia') {
      const sh = SpreadsheetApp.openById(ID_ASISTENCIA).getSheetByName('Asistencia');
      if (yaExiste(sh, 10, id)) return salida({ ok: true, repetido: true });
      sh.appendRow([ahora, limpiar(d.nombre), "'" + limpiar(d.celular), limpiar(d.junta), limpiar(d.cargo),
        limpiar(d.zona), limpiar(d.mesa1), limpiar(d.mesa2), limpiar(d.acepto), id]);

    } else if (d.tipo === 'opinion') {
      const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Opiniones');
      if (yaExiste(sh, 1, id)) return salida({ ok: true, repetido: true });
      sh.appendRow([id, ahora, Number(d.mesa), limpiar(d.mesaNombre), limpiar(d.tema), limpiar(d.problema),
        limpiar(d.otro), limpiar(d.donde), limpiar(d.urgencia), limpiar(d.porque), limpiar(d.propone), limpiar(d.zona)]);

    } else if (d.tipo === 'ficha') {
      const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Fichas_Mesas');
      if (yaExiste(sh, 1, id)) return salida({ ok: true, repetido: true });
      sh.appendRow([id, ahora, Number(d.mesa), limpiar(d.mesaNombre), limpiar(d.tema), limpiar(d.vocero),
        limpiar(d.relator), limpiar(d.personas), limpiar(d.problema), limpiar(d.sectores), limpiar(d.c1),
        limpiar(d.c2), limpiar(d.c3), limpiar(d.consecuencias), limpiar(d.poblacion), limpiar(d.s1),
        limpiar(d.s2), limpiar(d.s3), limpiar(d.gobernacion), limpiar(d.entidades), limpiar(d.junta), limpiar(d.mensaje)]);

    } else {
      return salida({ ok: false, error: 'tipo desconocido' });
    }
    return salida({ ok: true });
  } catch (err) {
    return salida({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Para probar: al abrir la dirección /exec en el navegador debe decir "conectada".
function doGet() {
  return salida({ ok: true, mensaje: 'Las mesas de El Espinal están conectadas a la hoja.' });
}

function yaExiste(sh, col, id) {
  if (!id || sh.getLastRow() < 2) return false;
  return !!sh.getRange(2, col, sh.getLastRow() - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
}

function limpiar(v) {
  v = String(v == null ? '' : v).slice(0, 1000);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // evita que alguien escriba fórmulas
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
