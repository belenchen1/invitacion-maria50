/**
 * RSVP Backend — Emilia 50
 * ══════════════════════════════════════════════════════════
 *
 * PASOS PARA CONFIGURAR:
 *
 * 1. Crear una hoja de cálculo nueva en Google Sheets.
 *    - Renombrá la primera hoja a "Invitados"
 *    - Pegá la lista de invitados en la columna A (sin encabezado, una persona por fila)
 *      o dejá que las confirmaciones se vayan registrando solas.
 *    - La columna B será "Confirmado" (se llena automáticamente con "Si")
 *    - La columna C será la fecha/hora de confirmación
 *
 *    Estructura sugerida de la hoja "Invitados":
 *    | A (Nombre)              | B (Confirmado) | C (Fecha)          |
 *    |-------------------------|----------------|--------------------|
 *    | Emilia Fernandez        | Si             | 30/12/2026 20:15   |
 *    | Belén Chen              |                |                    |
 *    | ...                     |                |                    |
 *
 * 2. En la hoja de cálculo: Extensiones > Apps Script
 *    - Borrar el código que viene por defecto
 *    - Pegar TODO el contenido de este archivo
 *    - Guardar (Ctrl+S)
 *
 * 3. Desplegar como aplicación web:
 *    - Botón "Implementar" > "Nueva implementación"
 *    - Tipo: Aplicación web
 *    - Ejecutar como: Yo (tu cuenta de Google)
 *    - Quién tiene acceso: Cualquier persona
 *    - Clic en "Implementar" → Autorizar → Copiar la URL
 *
 * 4. En index.html, reemplazar la línea:
 *    const APPS_SCRIPT_URL = 'REPLACE_WITH_YOUR_APPS_SCRIPT_URL';
 *    con la URL que copiaste en el paso anterior.
 *
 * 5. Cada vez que modifiques este archivo, creá una NUEVA implementación
 *    (no actualices la existente) para que los cambios tomen efecto.
 * ══════════════════════════════════════════════════════════
 */

// Nombre de la hoja dentro del Google Spreadsheet
var SHEET_NAME = 'Invitados';

// Fecha límite para confirmar: fin del 23/01/2027 (hora de Argentina, UTC-3)
var RSVP_DEADLINE = new Date('2027-01-23T23:59:59-03:00');

/**
 * ¿Ya cerró el plazo para confirmar?
 */
function isClosed() {
  return new Date().getTime() > RSVP_DEADLINE.getTime();
}

/**
 * Manejador principal de peticiones GET.
 * Parámetros de query:
 *   action=confirm&name=Nombre Apellido  →  confirma la asistencia
 *   action=list                          →  devuelve la lista con estados
 */
function doGet(e) {
  var params = e && e.parameter ? e.parameter : {};
  var action = params.action || 'list';
  var result;

  try {
    if (action === 'confirm' || action === 'decline' || action === 'clear') {
      if (!params.name) throw new Error('Falta el parámetro "name"');
      if (isClosed()) throw new Error('El plazo para confirmar cerró el 23 de enero');
      if (action === 'clear') {
        result = clearGuestStatus(params.name);
      } else {
        result = setGuestStatus(params.name, action === 'confirm' ? 'Si' : 'No');
      }
    } else {
      result = listGuests();
    }
  } catch (err) {
    result = { success: false, error: err.message };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Devuelve todos los invitados con su estado de confirmación.
 */
function listGuests() {
  var ws = getSheet();
  var data = ws.getDataRange().getValues();
  var guests = [];
  for (var i = 0; i < data.length; i++) {
    var name = String(data[i][0] || '').trim();
    if (!name) continue;
    guests.push({
      name: name,
      confirmed: String(data[i][1] || '').toLowerCase() === 'si'
    });
  }
  return { success: true, guests: guests };
}

/**
 * Actualiza el estado de un invitado ('Si' o 'No').
 * Si el nombre no se encuentra, lo agrega al final.
 */
function setGuestStatus(name, status) {
  var ws = getSheet();
  var data = ws.getDataRange().getValues();
  var now = Utilities.formatDate(
    new Date(),
    'America/Argentina/Buenos_Aires',
    'dd/MM/yyyy HH:mm'
  );

  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === name.trim()) {
      ws.getRange(i + 1, 2).setValue(status);
      ws.getRange(i + 1, 3).setValue(now);
      return { success: true, name: name, status: status, row: i + 1 };
    }
  }

  var lastRow = ws.getLastRow() + 1;
  ws.getRange(lastRow, 1).setValue(name.trim());
  ws.getRange(lastRow, 2).setValue(status);
  ws.getRange(lastRow, 3).setValue(now);
  return { success: true, name: name, status: status, row: lastRow, note: 'agregado' };
}

/**
 * Desmarca a un invitado: deja el nombre pero vacía las columnas
 * "Confirmado" (B) y "Fecha" (C). Vuelve al estado "sin responder".
 * Si el nombre no existe, no hace nada (no agrega filas vacías).
 */
function clearGuestStatus(name) {
  var ws = getSheet();
  var data = ws.getDataRange().getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === name.trim()) {
      ws.getRange(i + 1, 2).setValue('');
      ws.getRange(i + 1, 3).setValue('');
      return { success: true, name: name, status: '', row: i + 1, note: 'limpiado' };
    }
  }
  return { success: true, name: name, status: '', note: 'no encontrado' };
}

/**
 * Helper: obtiene la hoja de invitados.
 * Busca por nombre; si no la encuentra usa la primera hoja disponible.
 */
function getSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName(SHEET_NAME);
  if (!ws) {
    ws = ss.getSheets()[0]; // fallback a la primera hoja
  }
  return ws;
}
