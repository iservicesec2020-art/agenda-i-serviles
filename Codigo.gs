/**
 * AGENDA DE RESERVAS - Limpieza y mantenimiento de aire
 * 1. Pegue su clave de Telegram en TELEGRAM_TOKEN (abajo).
 * 2. Invente una clave para su panel en CLAVE_PANEL.
 * 3. Ejecute la función "activar".
 */
const CONFIG = {
  NEGOCIO: 'Limpieza y Mantenimiento de Aire', // nombre de su negocio
  WHATSAPP: '593960728130', // su número (0960728130) con código de Ecuador
  TELEGRAM_TOKEN: '',  // <-- PEGUE AQUÍ, entre las comillas, la clave de @BotFather
  CLAVE_PANEL: '0930997119', // clave de su panel (no la comparta)
  HORARIOS: [        // 3 turnos sin choques
    { inicio: '08:00', fin: '10:00' },
    { inicio: '11:30', fin: '13:30' },
    { inicio: '15:00', fin: '17:00' }
  ],
  MAX_POR_DIA: 3,
  DIAS_ADELANTE: 365,        // se puede reservar hasta un año adelante
  HORAS_ANTICIPACION: 2,     // mínimo de horas antes del turno
  MAX_POR_TELEFONO: 3,       // reservas pendientes por cliente (evita abusos)
  ZONA: 'America/Guayaquil',
  SERVICIOS: ['Limpieza de aire', 'Mantenimiento', 'Limpieza y mantenimiento', 'Otro']
};

const ENCABEZADOS = ['Registrado', 'Fecha', 'Hora', 'Nombre', 'Teléfono',
                     'Dirección', 'Servicio', 'Lo que desea', 'Estado'];

/** Ejecute esta función: crea las hojas y conecta su Telegram. */
function activar() {
  if (!esDueno_()) {
    console.log('Solo el dueño puede activar la agenda, desde el editor.');
    return;
  }
  prepararHojas_();
  console.log('Hojas listas.');
  conectarTelegram_();
}

function prepararHojas_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('ID_HOJA', ss.getId());
  ss.setSpreadsheetTimeZone(CONFIG.ZONA);

  if (!ss.getSheetByName('Reservas')) {
    const h = ss.insertSheet('Reservas');
    h.getRange(1, 1, 1, ENCABEZADOS.length).setValues([ENCABEZADOS]).setFontWeight('bold');
    h.setFrozenRows(1);
    h.getRange('A:H').setNumberFormat('@');
    const regla = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Confirmada', 'Atendida', 'Cancelada'], true).build();
    h.getRange('I2:I').setDataValidation(regla);
  }
  if (!ss.getSheetByName('Bloqueos')) {
    const b = ss.insertSheet('Bloqueos');
    b.getRange(1, 1, 1, 2).setValues([['Fecha (dd/mm/aaaa)', 'Motivo']]).setFontWeight('bold');
    b.setFrozenRows(1);
    b.getRange('A:A').setNumberFormat('@');
  }
}

// El enlace normal es para clientes; el que termina en ?panel=1 es el suyo.
function doGet(e) {
  const panel = !!(e && e.parameter && e.parameter.panel);
  return HtmlService.createHtmlOutputFromFile(panel ? 'Panel' : 'Index')
    .setTitle(panel ? 'Mi Agenda' : CONFIG.NEGOCIO)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Conecta las páginas publicadas fuera de Google (por ejemplo, en GitHub).
function doPost(e) {
  let r;
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.funcion === 'obtenerDisponibilidad') r = obtenerDisponibilidad();
    else if (p.funcion === 'crearReserva') r = crearReserva(p.dato);
    else if (p.funcion === 'admin') r = admin(p.dato);
    else r = fallo_('Solicitud no válida.');
  } catch (err) {
    console.error(err);
    r = fallo_('No se pudo completar la solicitud.');
  }
  return ContentService.createTextOutput(JSON.stringify(r))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Devuelve los turnos libres. No envía datos de otros clientes. */
function obtenerDisponibilidad() {
  const datos = leerDatos_();
  const hoy = hoy_();
  const dias = {};
  const revisar = Object.keys(datos.porDia).concat(Object.keys(datos.bloqueados), [hoy]);
  revisar.forEach(function (f) { dias[f] = libres_(f, datos); });
  const reservados = {}; // solo las horas, para mostrar "Reservado"
  Object.keys(datos.porDia).forEach(function (f) {
    if (f >= hoy) reservados[f] = datos.porDia[f];
  });
  return {
    activa: agendaActiva_(),
    negocio: CONFIG.NEGOCIO,
    whatsapp: CONFIG.WHATSAPP,
    horarios: CONFIG.HORARIOS,
    servicios: CONFIG.SERVICIOS,
    hoy: hoy,
    limite: sumarDias_(hoy, CONFIG.DIAS_ADELANTE),
    dias: dias,
    reservados: reservados
  };
}

function crearReserva(p) {
  p = p || {};
  if (p.web) return fallo_('No se pudo registrar la reserva.'); // trampa anti-robots
  const fecha = String(p.fecha || '');
  const hora = String(p.hora || '');
  const nombre = limpiar_(p.nombre, 80);
  const telefono = limpiar_(p.telefono, 20);
  const direccion = limpiar_(p.direccion, 200);
  const servicio = String(p.servicio || '');
  const detalle = limpiar_(p.detalle, 600);
  const digitos = telefono.replace(/\D/g, '');

  if (nombre.length < 3) return fallo_('Escriba su nombre.');
  if (digitos.length < 7 || digitos.length > 15) return fallo_('Escriba un teléfono válido.');
  if (direccion.length < 5) return fallo_('Escriba la dirección del servicio.');
  if (CONFIG.SERVICIOS.indexOf(servicio) === -1) return fallo_('Elija un servicio.');
  if (servicio === 'Otro' && !detalle) return fallo_('Escriba qué servicio desea.');

  const candado = LockService.getScriptLock(); // evita dos reservas al mismo tiempo
  if (!candado.tryLock(20000)) return fallo_('Hay muchas solicitudes. Intente otra vez.');
  try {
    if (!agendaActiva_()) return fallo_('La agenda está cerrada por el momento.');
    const datos = leerDatos_();
    if (libres_(fecha, datos).indexOf(hora) === -1) {
      return fallo_('Ese turno ya no está disponible. Elija otro.');
    }
    const hoy = hoy_();
    const pendientes = datos.activas.filter(function (r) {
      return r.fecha >= hoy && r.telefono === digitos;
    }).length;
    if (pendientes >= CONFIG.MAX_POR_TELEFONO) {
      return fallo_('Ya tiene varias reservas pendientes. Contáctenos para agendar más.');
    }
    const h = hoja_('Reservas');
    const n = h.getLastRow() + 1;
    if (n > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 100);
    const registrado = Utilities.formatDate(new Date(), CONFIG.ZONA, 'dd/MM/yyyy HH:mm');
    h.getRange(n, 1, 1, ENCABEZADOS.length).setNumberFormat('@').setValues([[
      registrado, fecha, hora, seguro_(nombre), seguro_(telefono),
      seguro_(direccion), servicio, seguro_(detalle), 'Confirmada'
    ]]);
    SpreadsheetApp.flush();
  } finally {
    candado.releaseLock();
  }

  try {
    avisar_(fecha, hora, nombre, telefono, direccion, servicio, detalle);
  } catch (e) { console.error(e); } // la reserva ya quedó guardada
  return { ok: true };
}

// ---------- Panel del dueño ----------

/** Única entrada del panel. Siempre exige la clave. */
function admin(p) {
  p = p || {};
  const candado = LockService.getScriptLock();
  if (!candado.tryLock(20000)) return fallo_('Sistema ocupado. Intente otra vez.');
  try {
    const cache = CacheService.getScriptCache();
    const fallos = Number(cache.get('fallos') || 0);
    if (CONFIG.CLAVE_PANEL.length < 8) {
      return negar_('Falta poner en el código una CLAVE_PANEL de 8 caracteres o más.');
    }
    if (fallos >= 10) return negar_('Demasiados intentos. Espere 15 minutos.');
    if (p.clave !== CONFIG.CLAVE_PANEL) {
      cache.put('fallos', String(fallos + 1), 900);
      return negar_('Clave incorrecta.');
    }

    let error = '';
    if (p.accion === 'encender') {
      PropertiesService.getScriptProperties()
        .setProperty('APAGADA', p.activa === true ? 'no' : 'si');
    } else if (p.accion === 'estado') {
      error = cambiarEstado_(p);
    } else if (p.accion === 'bloquear') {
      error = bloquear_(String(p.fecha || ''), p.bloquear === true);
    }
    SpreadsheetApp.flush();
    const respuesta = datosPanel_();
    respuesta.ok = !error;
    respuesta.mensaje = error;
    return respuesta;
  } finally {
    candado.releaseLock();
  }
}

function negar_(mensaje) { return { ok: false, sinAcceso: true, mensaje: mensaje }; }

function agendaActiva_() {
  return PropertiesService.getScriptProperties().getProperty('APAGADA') !== 'si';
}

function datosPanel_() {
  const hoy = hoy_();
  const rango = hoja_('Reservas').getDataRange();
  const valores = rango.getValues();
  const textos = rango.getDisplayValues();
  const reservas = [];
  for (let i = 1; i < valores.length; i++) {
    const fecha = fecha_(valores[i][1]);
    const estado = String(valores[i][8]).trim() || 'Confirmada';
    if (!fecha || fecha < hoy || estado.toLowerCase() === 'cancelada') continue;
    const t = textos[i];
    reservas.push({ fila: i + 1, fecha: fecha, hora: hora_(t[2]), nombre: t[3],
      telefono: t[4], direccion: t[5], servicio: t[6], detalle: t[7], estado: estado });
  }
  reservas.sort(function (a, b) { return (a.fecha + a.hora).localeCompare(b.fecha + b.hora); });
  const bloqueos = hoja_('Bloqueos').getDataRange().getValues().slice(1)
    .map(function (f) { return fecha_(f[0]); })
    .filter(function (f) { return f && f >= hoy; }).sort();
  return { activa: agendaActiva_(), hoy: hoy, reservas: reservas, bloqueos: bloqueos };
}

// Verifica que la fila siga siendo la misma (por si se ordenó la hoja).
function cambiarEstado_(p) {
  if (['Atendida', 'Cancelada'].indexOf(p.estado) === -1) return 'Estado no válido.';
  const fila = Number(p.fila);
  const h = hoja_('Reservas');
  if (!(fila >= 2 && fila <= h.getLastRow() && Math.floor(fila) === fila)) {
    return 'La lista cambió. Revise e intente otra vez.';
  }
  const rango = h.getDataRange();
  const v = rango.getValues()[fila - 1];
  const t = rango.getDisplayValues()[fila - 1];
  if (fecha_(v[1]) !== p.fecha || hora_(t[2]) !== p.hora || t[4] !== p.telefono) {
    return 'La lista cambió. Revise e intente otra vez.';
  }
  h.getRange(fila, 9).setValue(p.estado);
  return '';
}

function bloquear_(fecha, bloquear) {
  if (!fechaReal_(fecha) || fecha < hoy_()) return 'Elija una fecha válida.';
  const h = hoja_('Bloqueos');
  const filas = h.getDataRange().getValues();
  for (let i = filas.length - 1; i >= 1; i--) {
    if (fecha_(filas[i][0]) === fecha) h.deleteRow(i + 1);
  }
  if (bloquear) {
    const n = h.getLastRow() + 1;
    if (n > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 100);
    h.getRange(n, 1, 1, 2).setNumberFormat('@')
      .setValues([[fecha.split('-').reverse().join('/'), 'Desde el panel']]);
  }
  return '';
}

// ---------- Funciones internas ----------

// Envía al teléfono del dueño la reserva nueva y el horario de ese día.
function avisar_(fecha, hora, nombre, telefono, direccion, servicio, detalle) {
  const dia = fecha.split('-').reverse().join('/');
  enviarAlTelefono_(
    'NUEVA RESERVA\n' +
    'Fecha: ' + dia + '\nHora: ' + hora + '\nNombre: ' + nombre + '\nTeléfono: ' + telefono +
    '\nDirección: ' + direccion + '\nServicio: ' + servicio + '\nDetalle: ' + (detalle || '-') +
    '\n\nHORARIO DEL ' + dia + '\n' + horarioDelDia_(fecha));
}

function enviarAlTelefono_(mensaje) {
  const chat = PropertiesService.getScriptProperties().getProperty('CHAT_TELEGRAM');
  if (!CONFIG.TELEGRAM_TOKEN || !chat) {
    console.log('Telegram no está conectado: ejecute la función activar.');
    return false;
  }
  const r = telegram_('sendMessage', { chat_id: chat, text: mensaje });
  if (!r.ok) console.log('Telegram no envió el mensaje: ' + r.description);
  return r.ok;
}

function telegram_(accion, datos) {
  const r = UrlFetchApp.fetch(
    'https://api.telegram.org/bot' + CONFIG.TELEGRAM_TOKEN.trim() + '/' + accion,
    { method: 'post', payload: datos || {}, muteHttpExceptions: true });
  return JSON.parse(r.getContentText());
}

// Busca su chat (el último que escribió al bot) y envía un mensaje de prueba.
function conectarTelegram_() {
  if (!CONFIG.TELEGRAM_TOKEN) {
    console.log('FALTA: pegue su clave en TELEGRAM_TOKEN, guarde y ejecute activar otra vez.');
    return;
  }
  const r = telegram_('getUpdates');
  if (!r.ok) {
    console.log('La clave no funcionó. Cópiela de nuevo desde BotFather. (' + r.description + ')');
    return;
  }
  const mensajes = r.result.filter(function (u) {
    return u.message && u.message.chat.type === 'private';
  });
  const props = PropertiesService.getScriptProperties();
  if (mensajes.length) {
    const chat = mensajes[mensajes.length - 1].message.chat;
    props.setProperty('CHAT_TELEGRAM', String(chat.id));
    console.log('Telegram conectado con: ' + chat.first_name);
  } else if (!props.getProperty('CHAT_TELEGRAM')) {
    console.log('FALTA: abra su bot en Telegram, escriba hola y ejecute activar otra vez.');
    return;
  }
  if (enviarAlTelefono_('✅ Su agenda está conectada. Aquí le llegarán las reservas.')) {
    console.log('LISTO: revise su Telegram.');
  }
}

// Los clientes que usan el enlace no pueden activar la agenda.
function esDueno_() {
  const quien = Session.getActiveUser().getEmail();
  return quien !== '' && quien === Session.getEffectiveUser().getEmail();
}

function horarioDelDia_(fecha) {
  const rango = hoja_('Reservas').getDataRange();
  const valores = rango.getValues();
  const textos = rango.getDisplayValues();
  const citas = {};
  for (let i = 1; i < valores.length; i++) {
    if (fecha_(valores[i][1]) !== fecha) continue;
    if (String(valores[i][8]).trim().toLowerCase() === 'cancelada') continue;
    const h = hora_(textos[i][2]) || 'Sin hora';
    citas[h] = textos[i][3] + ' | ' + textos[i][4] + ' | ' + textos[i][5] + ' | ' + textos[i][6];
  }
  const horas = CONFIG.HORARIOS.map(function (s) { return s.inicio; });
  Object.keys(citas).forEach(function (h) { if (horas.indexOf(h) === -1) horas.push(h); });
  return horas.sort().map(function (h) { return h + '  ' + (citas[h] || 'Libre'); }).join('\n');
}

function fallo_(mensaje) { return { ok: false, mensaje: mensaje }; }

function limpiar_(v, max) { return String(v || '').trim().slice(0, max); }

// Impide que un texto del cliente se ejecute como fórmula en la hoja.
function seguro_(t) { return /^[=+\-@]/.test(t) ? "'" + t : t; }

function hoja_(nombre) {
  const id = PropertiesService.getScriptProperties().getProperty('ID_HOJA');
  if (!id) throw new Error('Falta ejecutar la función activar.');
  return SpreadsheetApp.openById(id).getSheetByName(nombre);
}

function hoy_() { return Utilities.formatDate(new Date(), CONFIG.ZONA, 'yyyy-MM-dd'); }

function sumarDias_(iso, n) {
  const d = new Date(iso + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

// Acepta fechas escritas por la página o a mano (dd/mm/aaaa).
function fecha_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, CONFIG.ZONA, 'yyyy-MM-dd');
  }
  const t = String(v).trim();
  let m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return m[1] + '-' + dos_(m[2]) + '-' + dos_(m[3]);
  m = t.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) return m[3] + '-' + dos_(m[2]) + '-' + dos_(m[1]);
  return '';
}

function hora_(t) {
  const m = String(t).trim().match(/^(\d{1,2}):(\d{2})/);
  if (!m) return '';
  let h = Number(m[1]);
  if (/p\.?\s*m/i.test(t) && h < 12) h += 12;
  return dos_(h) + ':' + m[2];
}

function dos_(n) { return ('0' + n).slice(-2); }

function leerDatos_() {
  const datos = { porDia: {}, bloqueados: {}, activas: [] };
  const rango = hoja_('Reservas').getDataRange();
  const valores = rango.getValues();
  const textos = rango.getDisplayValues();
  for (let i = 1; i < valores.length; i++) {
    const fecha = fecha_(valores[i][1]);
    const estado = String(valores[i][8]).trim().toLowerCase();
    if (!fecha || estado === 'cancelada') continue; // cancelada = turno libre
    const hora = hora_(textos[i][2]);
    (datos.porDia[fecha] = datos.porDia[fecha] || []).push(hora);
    datos.activas.push({ fecha: fecha, telefono: String(textos[i][4]).replace(/\D/g, '') });
  }
  const bloqueos = hoja_('Bloqueos').getDataRange().getValues();
  for (let j = 1; j < bloqueos.length; j++) {
    const f = fecha_(bloqueos[j][0]);
    if (f) datos.bloqueados[f] = true;
  }
  return datos;
}

function libres_(fecha, datos) {
  const hoy = hoy_();
  if (!fechaReal_(fecha)) return [];
  if (fecha < hoy || fecha > sumarDias_(hoy, CONFIG.DIAS_ADELANTE)) return [];
  if (new Date(fecha + 'T12:00:00Z').getUTCDay() === 0) return []; // domingo cerrado
  if (datos.bloqueados[fecha]) return [];
  const ocupadas = datos.porDia[fecha] || [];
  if (ocupadas.length >= CONFIG.MAX_POR_DIA) return [];
  const ahora = Utilities.formatDate(new Date(), CONFIG.ZONA, 'HH:mm').split(':');
  const minimo = Number(ahora[0]) * 60 + Number(ahora[1]) + CONFIG.HORAS_ANTICIPACION * 60;
  return CONFIG.HORARIOS.map(function (s) { return s.inicio; }).filter(function (inicio) {
    const p = inicio.split(':');
    if (fecha === hoy && Number(p[0]) * 60 + Number(p[1]) < minimo) return false;
    return ocupadas.indexOf(inicio) === -1;
  });
}

// Rechaza fechas imposibles como 2027-02-31.
function fechaReal_(f) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(f)) return false;
  const d = new Date(f + 'T12:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === f;
}
