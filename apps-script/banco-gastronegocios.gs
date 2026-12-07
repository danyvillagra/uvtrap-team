/**
 * UVTRAP TEAM — Lector de avisos Itaú
 * Va en un proyecto de Apps Script de la cuenta gastronegocios@gmail.com (la que recibe los avisos de Itaú).
 * Lee "Aviso de transferencia enviada / recibida / entre cuentas" y los manda a la planilla de la app (pestaña BANCO).
 * Solo lee correos de info@itau.com.py; no modifica ni borra nada.
 *
 * Una sola vez: completar CLAVE con el valor de BANCO_KEY y ejecutar instalar().
 */
const API = 'https://script.google.com/macros/s/AKfycbyjA8jmNvMXSwhbXA9noL-czO7kum1al6onhrNQ2LVNjVA0YTwucMOL_khguESWYadZHg/exec';
const CLAVE = 'PEGAR_BANCO_KEY';
const INICIO = '2026/01/01'; // desde cuándo traer la primera vez

function textoMail_(m) {
  const ent = { nbsp: ' ', aacute: 'á', eacute: 'é', iacute: 'í', oacute: 'ó', uacute: 'ú', ntilde: 'ñ', Aacute: 'Á', Eacute: 'É', Iacute: 'Í', Oacute: 'Ó', Uacute: 'Ú', Ntilde: 'Ñ', amp: '&', quot: '"', lt: '<', gt: '>' };
  return m.getBody().replace(/<style[\s\S]*?<\/style>/gi, ' ').replace(/<[^>]+>/g, ' ')
    .replace(/&(#\d+|[a-zA-Z]+);/g, (x, c) => c[0] === '#' ? String.fromCharCode(Number(c.slice(1))) : (ent[c] !== undefined ? ent[c] : x))
    .replace(/\s+/g, ' ').trim().slice(0, 4000);
}
function enviar_(items) {
  for (let i = 0; i < items.length; i += 80) {
    const r = UrlFetchApp.fetch(API, { method: 'post', contentType: 'text/plain;charset=utf-8', muteHttpExceptions: true, payload: JSON.stringify({ a: 'bancoIngesta', key: CLAVE, items: items.slice(i, i + 80) }) });
    const j = JSON.parse(r.getContentText()); if (!j.ok) throw new Error(j.e);
  }
}
function fmt_(d) { return Utilities.formatDate(d, 'America/Asuncion', 'yyyy/MM/dd'); }

// Cada 15 minutos: trae lo de los últimos días (y, la primera vez, todo desde INICIO mes por mes)
function leerItau() {
  const p = PropertiesService.getScriptProperties();
  const t0 = Date.now();
  let desde = p.getProperty('PROXIMO') || INICIO;
  while (Date.now() - t0 < 4 * 60 * 1000) {
    const d = new Date(desde.replace(/\//g, '-') + 'T12:00:00');
    const hasta = new Date(d); hasta.setDate(hasta.getDate() + 31);
    const q = 'from:info@itau.com.py subject:"Aviso de transferencia" after:' + desde + ' before:' + fmt_(hasta);
    const items = [];
    for (let s = 0; ; s += 100) {
      const th = GmailApp.search(q, s, 100);
      th.forEach(x => x.getMessages().forEach(m => { if (/itau/i.test(m.getFrom())) items.push({ mid: m.getId(), subj: m.getSubject(), fecha: m.getDate().toISOString(), txt: textoMail_(m) }); }));
      if (th.length < 100) break;
    }
    enviar_(items);
    if (hasta > new Date()) { // ya llegó a hoy: la próxima vez vuelve a mirar los últimos 3 días
      const r = new Date(); r.setDate(r.getDate() - 3); p.setProperty('PROXIMO', fmt_(r)); return items.length;
    }
    desde = fmt_(hasta); p.setProperty('PROXIMO', desde);
  }
}

function instalar() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('leerItau').timeBased().everyMinutes(15).create();
  Logger.log(leerItau());
}
