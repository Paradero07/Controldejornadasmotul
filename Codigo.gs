/**
 * ═══════════════════════════════════════════════════════
 *  WorkTrack · Codigo.gs  v2.0
 *  Google Apps Script — Backend
 *
 *  ⚠️ ÚNICO CAMBIO OBLIGATORIO:
 *     Pon el ID de tu Google Sheets en SHEETS_ID
 *
 *  Cómo obtener el ID:
 *  Abre tu Sheets → mira la URL:
 *  https://docs.google.com/spreadsheets/d/ →ESTE← /edit
 * ═══════════════════════════════════════════════════════
 */

// ── ⚠️ PEGA AQUÍ EL ID DE TU GOOGLE SHEETS ─────────────
const SHEETS_ID = '1BP_m6qN9w3AnEAFvdbK7yWmy3GwunnTzAXVMkxfqn_Y';

// ── Configuración ────────────────────────────────────────
const HORAS_JORNADA = 8;
const NOMBRE_HOJA   = 'Jornadas';
const ZONA_HORARIA  = 'America/Bogota'; // ← cambia si no estás en Colombia

// ── Cabeceras de la hoja ─────────────────────────────────
const CABECERAS = [
  'Fecha', 'Nombre', 'Cédula', 'Área',
  'Hora Entrada', 'Hora Salida',
  'Horas Trabajadas', 'Horas Extra', 'Estado'
];

// ════════════════════════════════════════════════════════
//  PUNTOS DE ENTRADA
// ════════════════════════════════════════════════════════

function doPost(e) {
  try {
    const datos  = JSON.parse(e.postData.contents);
    const accion = String(datos.accion || '').trim();
    if (accion === 'entrada') return registrarEntrada(datos);
    if (accion === 'salida')  return registrarSalida(datos);
    return responder(false, 'Acción desconocida: ' + accion);
  } catch (err) {
    return responder(false, 'Error: ' + err.message);
  }
}

function doGet() {
  const ahora = Utilities.formatDate(new Date(), ZONA_HORARIA, 'yyyy-MM-dd HH:mm:ss');
  return responder(true, 'API activa ✓  Hora servidor: ' + ahora);
}

// ════════════════════════════════════════════════════════
//  REGISTRAR ENTRADA
// ════════════════════════════════════════════════════════

function registrarEntrada(datos) {
  const hoja   = obtenerHoja();
  const hoy    = Utilities.formatDate(new Date(), ZONA_HORARIA, 'yyyy-MM-dd');
  const cedula = limpiar(datos.cedula);
  const nombre = limpiar(datos.nombre);

  // ¿Ya tiene entrada abierta hoy?
  const filas = hoja.getDataRange().getValues();
  for (let i = 1; i < filas.length; i++) {
    const f = filas[i];
    if (limpiar(f[2]) === cedula &&
        limpiar(f[0]) === hoy    &&
        limpiar(f[5]) === '') {
      return responder(false,
        nombre + ' ya tiene entrada a las ' + limpiar(f[4]) +
        '. Por favor registra primero la salida.'
      );
    }
  }

  // Guardar nueva entrada
  const horaEntrada = Utilities.formatDate(new Date(), ZONA_HORARIA, 'HH:mm:ss');

  hoja.appendRow([
    hoy,
    nombre,
    cedula,
    limpiar(datos.area) || 'Sin área',
    horaEntrada,
    '',
    '',
    '',
    'En curso'
  ]);

  // Forzar texto en columnas de hora para que Sheets no las convierta
  const ultima = hoja.getLastRow();
  hoja.getRange(ultima, 1, 1, 9).setNumberFormat('@');
  hoja.getRange(ultima, 1, 1, 9).setBackground('#dbeafe'); // azul claro

  return responder(true,
    '✅ Entrada registrada a las ' + horaEntrada + '. ¡Bienvenido/a, ' + nombre + '!'
  );
}

// ════════════════════════════════════════════════════════
//  REGISTRAR SALIDA
// ════════════════════════════════════════════════════════

function registrarSalida(datos) {
  const hoja   = obtenerHoja();
  const hoy    = Utilities.formatDate(new Date(), ZONA_HORARIA, 'yyyy-MM-dd');
  const cedula = limpiar(datos.cedula);
  const nombre = limpiar(datos.nombre);

  const filas  = hoja.getDataRange().getValues();
  let   filaGS = -1;
  let   horaEntrada = '';

  // Buscar de abajo hacia arriba la última entrada abierta
  for (let i = filas.length - 1; i >= 1; i--) {
    const cedulaFila = limpiar(filas[i][2]);
    const fechaFila  = limpiar(filas[i][0]);
    const salidaFila = limpiar(filas[i][5]);

    Logger.log('Fila %s | ced="%s"=?"%s" | fecha="%s"=?"%s" | salida="%s"',
      i + 1, cedulaFila, cedula, fechaFila, hoy, salidaFila);

    if (cedulaFila === cedula &&
        fechaFila  === hoy    &&
        salidaFila === '') {
      filaGS      = i + 1; // Sheets es base 1
      horaEntrada = limpiar(filas[i][4]);
      break;
    }
  }

  if (filaGS === -1) {
    return responder(false,
      '⚠️ No se encontró entrada activa para la cédula ' + cedula +
      ' el día de hoy (' + hoy + '). Registra primero la entrada.'
    );
  }

  // Calcular horas
  const horaSalida = Utilities.formatDate(new Date(), ZONA_HORARIA, 'HH:mm:ss');
  const horasTrab  = calcularHoras(horaEntrada, horaSalida);
  const extras     = Math.max(0, horasTrab - HORAS_JORNADA);

  // Escribir salida y cálculos
  hoja.getRange(filaGS, 6).setNumberFormat('@').setValue(horaSalida);
  hoja.getRange(filaGS, 7).setNumberFormat('0.00').setValue(parseFloat(horasTrab.toFixed(2)));
  hoja.getRange(filaGS, 8).setNumberFormat('0.00').setValue(parseFloat(extras.toFixed(2)));
  hoja.getRange(filaGS, 9).setValue(extras > 0 ? 'Con extras' : 'Completa');

  // Color: amarillo con extras, verde sin extras
  const color = extras > 0 ? '#fef9c3' : '#dcfce7';
  hoja.getRange(filaGS, 1, 1, 9).setBackground(color);

  const msg = extras > 0
    ? '✅ Salida a las ' + horaSalida + '. Trabajaste ' + fmtH(horasTrab) +
      ' — ' + fmtH(extras) + ' de horas extra 🔥'
    : '✅ Salida a las ' + horaSalida + '. Trabajaste ' + fmtH(horasTrab) + '. ¡Hasta mañana!';

  return responder(true, msg);
}

// ════════════════════════════════════════════════════════
//  HELPERS
// ════════════════════════════════════════════════════════

/** Abre el Sheets por ID — funciona cuando el script es llamado desde internet */
function obtenerHoja() {
  const ss   = SpreadsheetApp.openById(SHEETS_ID);
  let   hoja = ss.getSheetByName(NOMBRE_HOJA);

  if (!hoja) {
    hoja = ss.insertSheet(NOMBRE_HOJA);

    // Cabeceras
    const r = hoja.getRange(1, 1, 1, CABECERAS.length);
    r.setValues([CABECERAS]);
    r.setBackground('#111111')
     .setFontColor('#ffffff')
     .setFontWeight('bold')
     .setFontSize(11);

    hoja.setFrozenRows(1);

    // Anchos de columna
    const anchos = [105, 190, 120, 150, 110, 110, 150, 110, 110];
    anchos.forEach((w, i) => hoja.setColumnWidth(i + 1, w));
  }

  return hoja;
}

/** Limpia espacios y convierte a string */
function limpiar(v) {
  if (v === null || v === undefined) return '';
  // Si Sheets convirtió a Date, formatear como fecha o como hora
  if (v instanceof Date) {
    // Intentar detectar si es solo hora (año=1899) o fecha real
    if (v.getFullYear() <= 1899) {
      return Utilities.formatDate(v, ZONA_HORARIA, 'HH:mm:ss');
    }
    return Utilities.formatDate(v, ZONA_HORARIA, 'yyyy-MM-dd');
  }
  return String(v).trim().replace(/\s+/g, ' ');
}

/** Calcula diferencia en horas entre dos strings HH:mm:ss */
function calcularHoras(entrada, salida) {
  const p = str => str.split(':').map(Number);
  const [eh, em, es] = p(entrada);
  const [sh, sm, ss] = p(salida);
  return ((sh * 3600 + sm * 60 + ss) - (eh * 3600 + em * 60 + es)) / 3600;
}

/** Formatea horas decimales → '8h 30m' */
function fmtH(h) {
  const hrs  = Math.floor(h);
  const mins = Math.round((h - hrs) * 60);
  return mins > 0 ? hrs + 'h ' + mins + 'm' : hrs + 'h';
}

/** Respuesta JSON estándar */
function responder(exito, mensaje) {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: exito, mensaje: mensaje }))
    .setMimeType(ContentService.MimeType.JSON);
}
