/**
 * Cantad: registro por QR.
 * Sirve pegado en un proyecto suelto (script.google.com) o dentro de una Sheet.
 * 1) Ejecutar `setup` una vez (pide permisos; si no hay Sheet, crea "Cantad registros"
 *    en tu Drive y muestra su enlace en el registro). 2) Implementar como app web:
 *    Ejecutar como "Yo", acceso "Cualquier usuario". 3) La URL /exec va en SCRIPT_URL de index.html.
 */

const SITE = 'https://cantad.dexah.lat';
const LINKS = {
  grupo: 'https://groups.google.com/g/cantad-testers/about',
  activar: 'https://play.google.com/apps/testing/com.dexah.cantad',
  instalar: 'https://play.google.com/store/apps/details?id=com.dexah.cantad',
};
const GMAIL = /^[a-z0-9](?:[a-z0-9.+_-]*[a-z0-9])?@gmail\.com$/;
const HOJA = 'Registros';
const COL = { fecha: 1, email: 2, estado: 3 }; // estado: Enviado | Pendiente

function libro_() {
  const activo = SpreadsheetApp.getActive(); // existe solo si el script está dentro de una Sheet
  if (activo) return activo;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const nuevo = SpreadsheetApp.create('Cantad registros');
  props.setProperty('SHEET_ID', nuevo.getId());
  return nuevo;
}

function hoja_() {
  const ss = libro_();
  return ss.getSheetByName(HOJA) || ss.insertSheet(HOJA);
}

/** Una sola vez: encabezados + disparador que reenvía pendientes cada hora. */
function setup() {
  const sh = hoja_();
  if (sh.getLastRow() === 0) sh.appendRow(['Fecha', 'Gmail', 'Correo']);
  sh.setFrozenRows(1);
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('enviarPendientes').timeBased().everyHours(1).create();
  console.log('Listo. Tu hoja de registros: ' + libro_().getUrl());
}

/** Recibe el formulario de la web. Nunca falla hacia el usuario: el acceso no depende de esto. */
function doPost(e) {
  const email = String((e && e.parameter && e.parameter.email) || '').trim().toLowerCase();
  if (!GMAIL.test(email)) return ContentService.createTextOutput('invalid');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000); // evita filas duplicadas si llegan muchos a la vez
  try {
    const sh = hoja_();
    const existentes = sh.getLastRow() > 1
      ? sh.getRange(2, COL.email, sh.getLastRow() - 1, 1).getValues().flat()
      : [];
    if (existentes.includes(email)) return ContentService.createTextOutput('dup');
    sh.appendRow([new Date(), email, 'Pendiente']);
    const fila = sh.getLastRow();
    if (MailApp.getRemainingDailyQuota() > 0) {
      enviar_(email);
      sh.getRange(fila, COL.estado).setValue('Enviado');
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

/** Disparador horario: manda los que quedaron pendientes por el límite diario (~100 en Gmail personal). */
function enviarPendientes() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return; // lo intenta de nuevo en una hora
  try {
    const sh = hoja_();
    if (sh.getLastRow() < 2) return;
    const filas = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    filas.forEach((r, i) => {
      if (r[COL.estado - 1] !== 'Pendiente' || MailApp.getRemainingDailyQuota() < 1) return;
      enviar_(r[COL.email - 1]);
      sh.getRange(i + 2, COL.estado).setValue('Enviado');
    });
  } finally {
    lock.releaseLock();
  }
}

/** Mismo truco que la web: abre Google ya con la cuenta registrada. */
function conCuenta_(url, email) {
  return 'https://accounts.google.com/AccountChooser?Email=' + encodeURIComponent(email) +
    '&continue=' + encodeURIComponent(url + '?authuser=' + encodeURIComponent(email));
}

function enviar_(email) {
  MailApp.sendEmail({
    to: email,
    name: 'Cantad',
    subject: 'Tu acceso a Cantad',
    body: textoPlano_(email),
    htmlBody: html_(email),
  });
}

function textoPlano_(email) {
  return [
    'Gracias por registrarte en Cantad.',
    '',
    'Sigue estos tres pasos con tu cuenta ' + email + ':',
    '1. Únete: ' + conCuenta_(LINKS.grupo, email),
    '2. Activa tu acceso: ' + conCuenta_(LINKS.activar, email),
    '3. Instala Cantad (revisa que Play Store use ' + email + '): ' + LINKS.instalar,
    '',
    'Por ahora Cantad está disponible solo para Android.',
  ].join('\n');
}

function html_(email) {
  const paso = (n, titulo, texto, url, boton) => `
    <tr><td style="padding:0 0 12px">
      <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border:1px solid #E6E6E8;border-radius:16px">
        <tr><td style="padding:18px 20px">
          <div style="font:700 16px Roboto,Arial,sans-serif;color:#111">${n}. ${titulo}</div>
          <div style="font:400 14px/1.5 Roboto,Arial,sans-serif;color:#5F6368;margin-top:4px">${texto}</div>
          <a href="${url}" style="display:inline-block;margin-top:14px;padding:12px 22px;border-radius:12px;background:#111;color:#fff;text-decoration:none;font:700 15px Roboto,Arial,sans-serif">${boton}</a>
        </td></tr>
      </table>
    </td></tr>`;
  return `
<div style="background:#F5F5F7;padding:32px 16px">
  <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:480px;margin:0 auto;background:#fff;border-radius:24px">
    <tr><td style="padding:36px 28px 8px;text-align:center">
      <img src="${SITE}/assets/mail-logo.png" width="31" height="48" alt="Cantad" style="display:inline-block">
      <div style="font:600 34px Georgia,'Times New Roman',serif;color:#111;margin-top:12px">Cantad</div>
      <div style="font:400 16px/1.5 Roboto,Arial,sans-serif;color:#5F6368;margin-top:8px">Gracias por registrarte. Sigue estos tres pasos con tu cuenta <b style="color:#111">${email}</b>.</div>
    </td></tr>
    <tr><td style="padding:20px 28px 8px">
      <table role="presentation" width="100%" cellspacing="0" cellpadding="0">
        ${paso(1, 'Únete a Cantad', 'Toca «Unirse al grupo» y confírmalo en la ventana que aparece.', conCuenta_(LINKS.grupo, email), 'Unirme')}
        ${paso(2, 'Activa tu acceso', 'Toca «Convertirse en verificador». Si dice que no está disponible, espera un minuto y vuelve a intentarlo.', conCuenta_(LINKS.activar, email), 'Activar')}
        ${paso(3, 'Instala Cantad', 'En Play Store, revisa que arriba esté tu cuenta ' + email + ' y toca «Instalar».', LINKS.instalar, 'Instalar')}
      </table>
    </td></tr>
    <tr><td style="padding:8px 28px 32px;text-align:center;font:400 13px/1.5 Roboto,Arial,sans-serif;color:#9AA0A6">
      Por ahora Cantad está disponible solo para Android.<br>
      <i style="font-family:Georgia,serif">«Cantad a Jehová cántico nuevo.»</i> Salmo 96:1
    </td></tr>
  </table>
</div>`;
}

/** Prueba: registra tu propio Gmail como si viniera de la web y revisa tu bandeja. */
function probar() {
  const yo = Session.getEffectiveUser().getEmail();
  const r = doPost({ parameter: { email: yo } }).getContent();
  console.log('doPost →', r, 'para', yo);
  if (!GMAIL.test(yo)) console.log('Ojo: tu cuenta no es @gmail.com, así que doPost la rechaza a propósito.');
}
