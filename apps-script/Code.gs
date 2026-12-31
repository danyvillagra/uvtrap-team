/**
 * UVTRAP TEAM — API (Apps Script ligado a la planilla "UVTRAP TEAM - Base de datos")
 * Mantenido por Agente 001 (dany022.ia).
 * La app (GitHub Pages) llama a doPost con JSON en texto plano: {a: acción, t: token, ...}
 */

const TZ = 'America/Asuncion';
const TOKEN_DAYS = 30;

// Pestañas que ve todo el equipo
const TABS_TODOS = ['PRODUCTOS','UBICACIONES','CONTEOS','MOVIMIENTOS','RECETAS','TARIFAS','TALLER_OF','TALLER_REGISTROS',
  'CHAPAS_PEDIDOS','CHAPAS_LINEAS','CHAPAS_TANDAS','AGENDA','IMPORTACIONES','SOLICITUDES_COMPRA',
  'CONFIG','FACTURAS','FACTURAS_ANULADAS','FACTURAS_PENDIENTES','PEDIDOS','ENTREGAS','CLIENTES','PROVEEDORES','ST_ORDENES',
  'GESTION','COMENTARIOS','FACTURAS_BORRADOR','ACTIVIDADES','CHATTER','LOG_PEDIDOS','LOG_LINEAS','LOG_SALIDAS',
  'COMPRAS','COMPRAS_LINEAS','RECEPCIONES','RESUMENES','TAREAS','LOG_ESTADOS','COMPRAS_GESTION','CONTEOS_BORRADOR'];
const LOG_SAL_H = ['ID factura', 'Factura', 'Cliente', 'Fecha', 'Hora', 'Tipo', 'Desde', 'Despachado por', 'Comentario', 'Odoo', 'Remisión', 'Entregado a', 'Detalle'];
const LOG_EST_H = ['ID factura', 'Estado', 'Por', 'Fecha', 'Comentario'];
const COMPRAS_G_H = ['ID pedido', 'Pedido', 'Proveedor', 'Estado', 'Por', 'Fecha', 'Comentario'];
const CONTEOS_B_H = ['ID', 'Fecha', 'Hora', 'Ubicación', 'Contado por', 'Estado', 'Items', 'Validado por', 'Fecha validación'];
const VERSION_DATOS = '20'; // al subirla, migrar_() agrega las pestañas y columnas nuevas
const CHAPA_IDS = [36, 147, 148, 154];
// códigos duplicados de Odoo que la app une en uno (igual que ALIAS en index.html)
const ALIAS_ = { 34: 33, 152: 69, 151: 103, 140: 138, 113: 141, 123: 141 };
const COMPRAS_H = ['ID', 'Pedido', 'Proveedor', 'Estado', 'Fecha', 'Prevista', 'Total', 'Origen', 'Link Odoo'];
const COMPRAS_LIN_H = ['ID pedido', 'ID línea', 'ID producto', 'Producto', 'Cantidad', 'Recibida', 'Unidad', 'Precio'];
const RECEP_H = ['Fecha', 'Hora', 'ID pedido', 'Pedido', 'Proveedor', 'Hacia', 'Recibido por', 'Odoo', 'Detalle'];
const RESUMENES_H = ['Fecha', 'Grupo', 'Hora', 'Resumen', 'Por'];
const TAREAS_H = ['ID', 'Creada', 'Grupo', 'Tarea', 'Responsable', 'Vence', 'Estado', 'Hecha por', 'Fecha hecha', 'Origen'];
const GESTION_H = ['Módulo', 'Referencia', 'Detalle', 'Cheque', 'No suma', 'Incobrable', 'Comentario', 'Actualizado por', 'Fecha'];
const COMENT_H = ['Fecha', 'Usuario', 'Módulo', 'Referencia', 'Detalle', 'Comentario'];
const TABS_ADMIN = ['GASTOS', 'FACTURA_LINEAS', 'BANCO'];
const BANCO_H = ['ID', 'Fecha', 'Hora', 'Tipo', 'Monto', 'Contraparte', 'Cuenta / Entidad', 'Concepto', 'Comprobante', 'Aviso', 'Origen', 'Conciliado con', 'Registrado por', 'Mail ID'];

// ───────────────────────── utilidades ─────────────────────────
const SHEET_ID = '1QmNBStr5MAYouhojG_NPicB9I18gQIjTt62tazbFx2M';
function ss_() { return SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID); }
function sh_(n) { const s = ss_().getSheetByName(n); if (!s) throw new Error('Falta la pestaña ' + n); return s; }
function props_() { return PropertiesService.getScriptProperties(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fmt_(v) {
  if (!(v instanceof Date)) return v;
  if (v.getFullYear() < 1901) return Utilities.formatDate(v, TZ, 'HH:mm'); // celdas de hora
  return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
}
function hoy_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function ahora_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function hora_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm'); }
function config_(k, def) { try { const r = table_('CONFIG').r.find(x => x[0] === k); return r && r[1] !== '' ? r[1] : def; } catch (e) { return def; } }
function linkFac_(id) { return odooCfg_().url + '/web#id=' + id + '&model=account.invoice&view_type=form&action=210&menu_id=85'; }
// pestañas y columnas nuevas: se crean una sola vez por versión
function migrar_() {
  if (props_().getProperty('DATOS_V') === VERSION_DATOS) return;
  ensureCols_('MOVIMIENTOS', ['Hora']); ensureCols_('CONTEOS', ['Hora']); ensureCols_('CHAPAS_TANDAS', ['Odoo']);
  ensureTab_('LOG_SALIDAS', LOG_SAL_H); ensureTab_('LOG_ESTADOS', LOG_EST_H); ensureTab_('COMPRAS_GESTION', COMPRAS_G_H); ensureTab_('CONTEOS_BORRADOR', CONTEOS_B_H);
  ensureTab_('RECEPCIONES', RECEP_H); ensureTab_('TAREAS', TAREAS_H);
  ensureTab_('PERSONAL', PERSONAL_H); ensureTab_('PER_HABERES', PER_HAB_H); ensureTab_('PER_PAGOS', PER_PAG_H);
  props_().setProperty('DATOS_V', VERSION_DATOS);
}
function uid_(p) { return p + '-' + Utilities.getUuid().slice(0, 8); }
function num_(v) { const n = Number(String(v).replace(',', '.')); return isNaN(n) ? 0 : n; }

function table_(name) {
  const v = sh_(name).getDataRange().getValues();
  const h = (v.shift() || []).map(String);
  return { h: h, r: v.map(r => r.map(fmt_)) };
}
// índice de columna por comienzo del encabezado
function ci_(h, prefix) {
  let i = h.indexOf(prefix);
  if (i < 0) i = h.findIndex(x => x.indexOf(prefix) === 0);
  if (i < 0) throw new Error('Columna no encontrada: ' + prefix);
  return i;
}
function append_(name, rows) {
  if (!rows.length) return;
  const s = sh_(name);
  const faltan = s.getLastRow() + rows.length - s.getMaxRows(); if (faltan > 0) s.insertRowsAfter(s.getMaxRows(), faltan + 200); // la hoja se quedó sin filas
  s.getRange(s.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
// arma una fila en el orden de los encabezados a partir de {prefijo: valor}
function row_(name, obj) {
  const h = sh_(name).getRange(1, 1, 1, sh_(name).getLastColumn()).getValues()[0].map(String);
  const r = h.map(() => '');
  // cada movimiento de hoy guarda su hora: así se sabe si fue antes o después del conteo del mismo día
  if (name === 'MOVIMIENTOS' && obj.Hora === undefined && obj.Fecha === hoy_()) obj.Hora = "'" + hora_();
  Object.keys(obj).forEach(k => { r[ci_(h, k)] = obj[k]; });
  return r;
}
function viernes_(fecha) {
  const d = new Date(fecha + 'T12:00:00');
  const add = (5 - d.getDay() + 7) % 7;
  d.setDate(d.getDate() + add);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

// ───────────────────────── seguridad ─────────────────────────
function salt_() {
  let s = props_().getProperty('SALT');
  if (!s) { s = Utilities.getUuid(); props_().setProperty('SALT', s); }
  return s;
}
function hash_(u, p) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt_() + '|' + u.toLowerCase() + '|' + p, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(b);
}
function users_() {
  const t = table_('USUARIOS');
  const iu = ci_(t.h, 'Usuario'), ia = ci_(t.h, 'Admin'), ik = ci_(t.h, 'Clave'), iac = ci_(t.h, 'Activo'), ir = ci_(t.h, 'Rol');
  let im = t.h.findIndex(x => x.indexOf('Debe cambiar') === 0);
  if (im < 0) { // agrega la columna la primera vez
    const s = sh_('USUARIOS'); s.getRange(1, t.h.length + 1).setValue('Debe cambiar'); im = t.h.length; t.h.push('Debe cambiar');
  }
  const iw = t.h.findIndex(x => x.indexOf('WhatsApp') === 0);
  return t.r.map((r, i) => ({ row: i + 2, u: String(r[iu]), rol: r[ir], admin: r[ia] === 'SI', hash: r[ik], activo: r[iac] !== 'NO', cambiar: r[im] === 'SI', ik: ik + 1, im: im + 1, wa: iw >= 0 ? String(r[iw] || '') : '' }));
}
function findUser_(u) { return users_().find(x => x.u.toLowerCase() === String(u).trim().toLowerCase()); }

function newToken_(u) {
  const t = Utilities.getUuid().replace(/-/g, '');
  props_().setProperty('tok_' + t, JSON.stringify({ u: u, exp: Date.now() + TOKEN_DAYS * 864e5 }));
  return t;
}
function auth_(t) {
  if (!t) throw new Error('Sesión vencida');
  const raw = props_().getProperty('tok_' + t);
  if (!raw) throw new Error('Sesión vencida');
  const o = JSON.parse(raw);
  if (o.exp < Date.now()) { props_().deleteProperty('tok_' + t); throw new Error('Sesión vencida'); }
  const u = findUser_(o.u);
  if (!u || !u.activo) throw new Error('Usuario inactivo');
  return u;
}

// ───────────────────────── entrada ─────────────────────────
function doGet() { return out_({ ok: true, app: 'UVTRAP TEAM API' }); }

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    const f = ACTIONS[b.a];
    if (!f) throw new Error('Acción desconocida');
    if (b.a === 'login') return out_({ ok: true, d: f(b) });
    if (b.a === 'bancoIngesta') { // lo llama el script de gastronegocios@gmail.com con la clave BANCO_KEY
      const k = props_().getProperty('BANCO_KEY');
      if (!k || b.key !== k) throw new Error('Clave de ingesta inválida');
      const lk = LockService.getScriptLock(); lk.waitLock(30000);
      try { return out_({ ok: true, d: f(b) }); } finally { lk.releaseLock(); }
    }
    const u = auth_(b.t);
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try { migrar_(); return out_({ ok: true, d: f(b, u) }); } finally { lock.releaseLock(); }
  } catch (err) {
    return out_({ ok: false, e: String(err.message || err) });
  }
}

function conteo_(fecha, hora, ubicacion, items, quien) {
  const rows = items.map(it => {
    const hasCalc = it.calc !== '' && it.calc !== null && it.calc !== undefined;
    const dif = hasCalc ? Math.round((num_(it.contada) - num_(it.calc)) * 1000) / 1000 : '';
    if (hasCalc && dif !== 0 && !String(it.com || '').trim()) throw new Error('Falta comentario en ' + it.producto + ' (diferencia ' + dif + ')');
    return row_('CONTEOS', {
      'Fecha': fecha, 'ID Odoo': it.id || '', 'Producto': it.producto, 'Ubicación': ubicacion,
      'Cantidad contada': num_(it.contada), 'Stock calculado': hasCalc ? num_(it.calc) : '', 'Diferencia': dif,
      'Comentario': it.com || '', 'Cargado por': quien, 'Hora': "'" + String(hora).slice(0, 5)
    });
  });
  append_('CONTEOS', rows);
  return rows.length;
}

// ── ayudantes de pedidos ──
function estadoFactura_(fid) {
  try { const i = odoo_('account.invoice', 'read', [[Number(fid)]], { fields: ['state'] })[0]; if (i) return i.state; } catch (e) { }
  const r = table_('LOG_PEDIDOS').r.find(x => String(x[0]) === String(fid)); return r && r[7] === 'Borrador' ? 'draft' : 'open'; // sin conexión: último dato sincronizado
}
function estadoPedido_(fid) { const r = table_('LOG_ESTADOS').r.filter(x => String(x[0]) === String(fid)).pop(); return r ? { estado: String(r[1]), por: r[2] } : { estado: '', por: '' }; }
// cantidad que falta entregar por producto de Odoo = líneas de la factura − lo que ya salió
function pendientePedido_(fid, prev) {
  const rem = {};
  table_('LOG_LINEAS').r.filter(l => String(l[0]) === String(fid)).forEach(l => { const k = String(l[1] || ''); if (k && num_(l[3]) > 0) rem[k] = (rem[k] || 0) + num_(l[3]); });
  prev.forEach(r => { let d = {}; try { d = JSON.parse(r[12] || '{}'); } catch (e) { } Object.keys(d).forEach(k => { if (rem[k] !== undefined) rem[k] = Math.max(0, rem[k] - num_(d[k])); }); });
  return rem;
}
// ── ayudantes de compras ──
function recibirOdoo_(o, qty, nota) {
  if (['draft', 'sent'].indexOf(o.state) >= 0) odoo_('purchase.order', 'button_confirm', [[o.id]]);
  const pk = odoo_('stock.picking', 'search_read', [[['purchase_id', '=', o.id], ['picking_type_code', '=', 'incoming'], ['state', 'not in', ['done', 'cancel']]]], { fields: ['id', 'name'] });
  if (!pk.length) throw new Error('El pedido no tiene recepción pendiente en Odoo');
  const r = 'Validada: ' + pk.map(p => odooValidar_(p.id, qty, '')).join(', ');
  try { odoo_('purchase.order', 'message_post', [[o.id]], { body: nota, message_type: 'comment', subtype: 'mail.mt_note' }); } catch (e) { }
  return r;
}
function solicitudRecibida_(po) { // la solicitud de compra de la app queda como recibida
  try {
    const t = table_('SOLICITUDES_COMPRA'); const ip = ci_(t.h, 'Pedido Odoo'), ie = ci_(t.h, 'Estado');
    t.r.forEach((r, i) => { if (String(r[ip]) === po && r[ie] !== 'Recibido') sh_('SOLICITUDES_COMPRA').getRange(i + 2, ie + 1).setValue('Recibido'); });
  } catch (e) { }
}
function compra_(po) {
  const o = odoo_('purchase.order', 'read', [[Number(po)]], { fields: ['name', 'partner_id', 'amount_total', 'state'] })[0];
  if (!o || o.state === 'cancel') throw new Error('No existe la orden de compra o está cancelada');
  return { id: o.id, name: o.name, prov: m2o_(o.partner_id), total: o.amount_total };
}
function compraLog_(c, estado, u, com) { append_('COMPRAS_GESTION', [[c.id, c.name, c.prov, estado, u.u, ahora_(), com || '']]); }
function tareaCompra_(c, tipo, txt, resp, u) {
  cerrarTareaCompra_(c.name, tipo, u.u);
  append_('TAREAS', [[uid_('TA'), ahora_(), 'INVENTARIO & COMPRAS', txt, resp, hoy_(), 'Pendiente', '', '', 'compra:' + c.name + ':' + tipo]]);
}
function cerrarTareaCompra_(po, tipo, quien) {
  const t = table_('TAREAS'); const ie = ci_(t.h, 'Estado'), io = ci_(t.h, 'Origen');
  t.r.forEach((r, i) => { if (r[io] === 'compra:' + po + ':' + tipo && r[ie] !== 'Hecha') sh_('TAREAS').getRange(i + 2, ie + 1, 1, 3).setValues([['Hecha', quien, ahora_()]]); });
}

const ACTIONS = {
  login: function (b) {
    const u = findUser_(b.u);
    if (!u || !u.activo) throw new Error('Usuario o clave incorrectos');
    const setup = props_().getProperty('SETUP_CODE');
    let cambiar = u.cambiar;
    if (!u.hash) {
      if (!setup || b.p !== setup) throw new Error('Usuario o clave incorrectos');
      cambiar = true;
    } else if (u.hash !== hash_(u.u, b.p)) {
      throw new Error('Usuario o clave incorrectos');
    }
    return { t: newToken_(u.u), u: u.u, rol: u.rol, admin: u.admin, cambiar: cambiar };
  },

  setPass: function (b, u) {
    if (!b.p || String(b.p).length < 6) throw new Error('La clave debe tener al menos 6 caracteres');
    const s = sh_('USUARIOS');
    s.getRange(u.row, u.ik).setValue(hash_(u.u, b.p));
    s.getRange(u.row, u.im).setValue('NO');
    return true;
  },

  resetPass: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const x = findUser_(b.u);
    if (!x) throw new Error('No existe el usuario');
    if (!b.p || String(b.p).length < 4) throw new Error('Clave temporal muy corta');
    const s = sh_('USUARIOS');
    s.getRange(x.row, x.ik).setValue(hash_(x.u, b.p));
    s.getRange(x.row, x.im).setValue('SI');
    return true;
  },

  data: function (b, u) {
    const tabs = TABS_TODOS.concat(u.admin ? TABS_ADMIN : []);
    const d = {};
    tabs.forEach(n => { try { d[n] = table_(n); } catch (e) { d[n] = { h: [], r: [] }; } });
    // Comisiones: solo el etiquetado o admin
    try {
      const c = table_('COMISIONES'); const iv = ci_(c.h, 'Visible para');
      d.COMISIONES = { h: c.h, r: c.r.filter(r => u.admin || String(r[iv]).toLowerCase() === u.u.toLowerCase()) };
    } catch (e) { d.COMISIONES = { h: [], r: [] }; }
    // Comisiones por vendedor (COM_*): cada uno ve solo lo suyo; el admin ve todo
    // Sueldos y pagos del personal (PERSONAL, PER_*): misma regla
    ['COM_VENDEDORES', 'COM_FACTURAS', 'COM_LINEAS', 'COM_RENDIR', 'PERSONAL', 'PER_HABERES', 'PER_PAGOS'].forEach(n => {
      try { const t = table_(n); const iu = ci_(t.h, 'Usuario'); d[n] = { h: t.h, r: t.r.filter(r => u.admin || String(r[iu]).toLowerCase() === u.u.toLowerCase()) }; }
      catch (e) { d[n] = { h: [], r: [] }; }
    });
    try {
      const inf = table_('INFORMES'); const iv = ci_(inf.h, 'Visible para');
      d.INFORMES = { h: inf.h, r: inf.r.filter(r => u.admin || !r[iv] || String(r[iv]).toLowerCase().split(/[,;]\s*/).indexOf(u.u.toLowerCase()) >= 0) };
    } catch (e) { d.INFORMES = { h: [], r: [] }; }
    d.USUARIOS = { h: ['Usuario', 'Rol', 'Admin', 'WhatsApp'], r: users_().filter(x => x.activo).map(x => [x.u, x.rol, x.admin ? 'SI' : 'NO', x.wa]) };
    d.yo = { u: u.u, rol: u.rol, admin: u.admin };
    // Cobros del banco que coinciden con facturas pendientes (lo ven todos; el detalle del banco solo el admin)
    try { d.BANCO_FAC = bancoFacturas_(); } catch (e) { d.BANCO_FAC = []; }
    d.bancoSync = props_().getProperty('BANCO_ULTIMO') || '';
    d.sync = props_().getProperty('ULTIMA_SYNC') || '';
    d.ts = ahora_();
    return d;
  },

  // Movimientos manuales: entrada, salida, traspaso, ajuste
  mov: function (b, u) {
    const rows = (b.items || []).map(it => row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': it.fecha || hoy_(), 'ID Odoo': it.id || '', 'Producto': it.producto,
      'Tipo': it.tipo, 'Desde': it.desde || '', 'Hacia': it.hacia || '', 'Cantidad': num_(it.cant),
      'Referencia': it.ref || '', 'Usuario': u.u, 'Comentario': it.com || ''
    }));
    append_('MOVIMIENTOS', rows);
    return rows.length;
  },

  // Conteo físico: uno cuenta y lo envía; otro lo valida (Miguel o el admin) y recién ahí vale como stock
  conteoEnviar: function (b, u) {
    if (['Oficina', 'Depósito', 'Taller'].indexOf(b.ubicacion) < 0) throw new Error('Falta la ubicación');
    const items = (b.items || []).filter(it => it.contada !== '' && it.producto).map(it => ({ id: it.id || '', producto: it.producto, contada: num_(it.contada) }));
    if (!items.length) throw new Error('No cargaste ninguna cantidad');
    const t = table_('CONTEOS_BORRADOR'); const s = sh_('CONTEOS_BORRADOR');
    t.r.forEach((r, i) => { if (r[3] === b.ubicacion && r[5] === 'Por validar') s.getRange(i + 2, 6).setValue('Reemplazado'); });
    append_('CONTEOS_BORRADOR', [[uid_('CB'), hoy_(), "'" + hora_(), b.ubicacion, u.u, 'Por validar', JSON.stringify(items), '', '']]);
    return items.length;
  },
  conteoValidar: function (b, u) {
    const t = table_('CONTEOS_BORRADOR'); const i = t.r.findIndex(r => r[0] === b.id); if (i < 0) throw new Error('No existe el conteo');
    const r = t.r[i]; if (r[5] !== 'Por validar') throw new Error('Este conteo ya está ' + String(r[5]).toLowerCase());
    if (!u.admin && u.u !== String(config_('valida_conteo', 'Miguel'))) throw new Error('El conteo lo valida ' + config_('valida_conteo', 'Miguel'));
    if (!u.admin && u.u === r[4]) throw new Error('Quien cuenta no valida: lo tiene que validar otra persona');
    const set = v => sh_('CONTEOS_BORRADOR').getRange(i + 2, 6, 1, 4).setValues([[v, r[6], u.u, ahora_()]]);
    if (b.descartar) { set('Descartado'); return 0; }
    const n = conteo_(r[1], r[2], r[3], b.items || [], r[4] + ' · validó ' + u.u);
    set('Validado'); return n;
  },

  // Registro de Taller: descuenta receta, suma producto, calcula pago
  taller: function (b, u) {
    const cant = num_(b.cantidad);
    if (cant <= 0) throw new Error('Cantidad inválida');
    if (!b.responsable) throw new Error('Falta el responsable');
    const rec = table_('RECETAS');
    const iF = ci_(rec.h, 'Producto final'), iE = ci_(rec.h, 'Etapa'), iId = ci_(rec.h, 'ID insumo'), iN = ci_(rec.h, 'Insumo'), iQ = ci_(rec.h, 'Cantidad');
    const lines = rec.r.filter(r => r[iF] === b.producto && String(r[iE]) === b.etapa && r[iN] && num_(r[iQ]) > 0);
    if (!lines.length) throw new Error('No hay receta para ' + b.producto);
    const fecha = b.fecha || hoy_();
    const ref = uid_('TL');
    const prods = table_('PRODUCTOS'); const pId = ci_(prods.h, 'ID Odoo'), pN = ci_(prods.h, 'Producto');
    const outId = (prods.r.find(r => r[pN] === b.producto) || [])[pId] || '';
    const final = b.etapa.indexOf('4') === 0;
    const movs = lines.map(r => row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': fecha, 'ID Odoo': r[iId], 'Producto': r[iN], 'Tipo': 'Consumo taller', 'Desde': 'Taller',
      'Cantidad': Math.round(num_(r[iQ]) * cant * 1000) / 1000, 'Referencia': ref, 'Usuario': u.u, 'Comentario': b.etapa + ' · ' + b.producto
    }));
    movs.push(row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': fecha, 'ID Odoo': outId, 'Producto': b.producto, 'Tipo': 'Producción', 'Hacia': final ? 'Depósito' : 'Taller',
      'Cantidad': cant, 'Referencia': ref, 'Usuario': u.u, 'Comentario': b.etapa
    }));
    append_('MOVIMIENTOS', movs);
    const pago = tarifa_(b.etapa, b.producto);
    append_('TALLER_REGISTROS', [row_('TALLER_REGISTROS', {
      'ID': ref, 'Fecha': fecha, 'OF': b.of || '', 'Etapa': b.etapa, 'Producto': b.producto, 'Cantidad': cant,
      'Responsable': b.responsable, 'Pago unitario': pago, 'Pago total': pago * cant, 'Semana': viernes_(fecha),
      'Pagado': 'NO', 'Comentario': (b.com || '') + ' [cargado por ' + u.u + ']'
    })]);
    if (b.of) avanzarOF_(b.of, cant, final);
    return { ref: ref, pago: pago * cant, consumos: movs.length - 1 };
  },

  ofNueva: function (b, u) {
    const id = 'OF-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmm');
    append_('TALLER_OF', [row_('TALLER_OF', {
      'OF': id, 'Fecha': b.fecha || hoy_(), 'Producto': b.producto, 'Cantidad planificada': num_(b.cantidad),
      'Cantidad hecha': 0, 'Responsable': b.responsable || '', 'Estado': 'Abierta', 'Comentario': (b.com || '') + ' [' + u.u + ']'
    })]);
    return id;
  },

  // Pago semanal (solo admin): marca pagado, guarda comprobante y genera gasto. Si viene bancoId, concilia el movimiento.
  pagar: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    return pagarTaller_(b.semana, b.responsable, { medio: b.medio, comprobante: b.comprobante, fecha: b.fecha, bancoId: b.bancoId, monto: b.monto, com: b.com, por: u.u });
  },

  // Pago manual (solo admin): si trae semana salda esos registros del Taller; si no, queda como gasto suelto
  pagoManual: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    if (!b.responsable) throw new Error('Falta a quién se pagó');
    if (b.semana) return pagarTaller_(b.semana, b.responsable, { medio: b.medio, comprobante: b.comprobante, fecha: b.fecha, monto: b.monto, com: b.com, por: u.u, manual: true });
    if (num_(b.monto) <= 0) throw new Error('Falta el monto');
    append_('GASTOS', [row_('GASTOS', {
      'ID': uid_('GA'), 'Fecha': b.fecha || hoy_(), 'Categoría': b.categoria || 'Taller', 'Concepto': b.concepto || 'Pago manual',
      'Pagado a': b.responsable, 'Monto Gs': num_(b.monto), 'Medio': b.medio || '', 'Origen': 'manual', 'Referencia': '',
      'Registrado por': u.u, 'Comprobante': b.comprobante || '', 'Comentario': b.com || ''
    })]);
    return { total: num_(b.monto), registros: 0 };
  },

  // ── Banco ──
  bancoIngesta: function (b) {
    const n = ingestaBanco_(b.items || []);
    props_().setProperty('BANCO_ULTIMO', ahora_());
    const c = conciliar_();
    try { syncPersonal_(); } catch (e) { logSync_('Banco', 'PER_PAGOS', 0, 'ERROR: ' + e.message); }
    return { nuevos: n, conciliados: c };
  },
  // Movimiento cargado a mano (efectivo, otro banco…), solo admin
  bancoManual: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    if (num_(b.monto) <= 0) throw new Error('Falta el monto');
    bancoTab_();
    append_('BANCO', [row_('BANCO', {
      'ID': uid_('BM'), 'Fecha': b.fecha || hoy_(), 'Hora': '', 'Tipo': b.tipo === 'Ingreso' ? 'Ingreso' : 'Egreso', 'Monto': num_(b.monto),
      'Contraparte': String(b.contraparte || '').toUpperCase(), 'Cuenta / Entidad': b.entidad || '', 'Concepto': b.concepto || '', 'Comprobante': b.comprobante || '',
      'Aviso': 'Manual', 'Origen': 'Manual', 'Registrado por': u.u
    })]);
    return { conciliados: conciliar_() };
  },
  bancoConciliar: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    return { conciliados: conciliar_() };
  },

  // ── Ventas y logística ──
  // Trae ahora los pedidos, las compras y las recepciones de Odoo (cualquier usuario, una vez por minuto)
  syncPedidos: function (b, u) {
    const ult = Number(props_().getProperty('SYNC_PED') || 0); if (Date.now() - ult < 60000) throw new Error('Recién se actualizó. Probá en un minuto.');
    props_().setProperty('SYNC_PED', String(Date.now()));
    syncLogistica_(linkFac_); syncCompras_(); syncRecepciones_();
    return { pedidos: table_('LOG_PEDIDOS').r.length };
  },
  // Pedido preparado (o quitar la marca)
  pedidoEstado: function (b, u) {
    const fid = String(b.factura || ''); if (!fid) throw new Error('Falta la factura');
    if (b.preparado && !b.remision && estadoFactura_(fid) === 'draft') throw new Error('La factura está en borrador: primero hay que validarla');
    append_('LOG_ESTADOS', [[fid, b.preparado ? (b.remision ? 'Preparado con remisión' : 'Preparado') : '', u.u, ahora_(), b.com || '']]);
    return true;
  },
  // Salida de mercadería: descuenta stock y valida la entrega en Odoo. Reglas de Dany (22/12):
  // nada sale sin factura validada o nota de remisión; el pedido parcial sale con nota de remisión; quien prepara no da la salida.
  salida: function (b, u) {
    const fid = String(b.factura || ''); if (!fid) throw new Error('Falta la factura');
    const prev = table_('LOG_SALIDAS').r.filter(r => String(r[0]) === fid);
    if (prev.some(r => !/parcial/i.test(r[5]))) throw new Error('Este pedido ya tiene la salida registrada');
    const sin = !!b.sinSalida; const desde = b.desde || 'Depósito'; const fecha = hoy_(); const hora = hora_();
    const remi = String(b.remision || '').trim(), quien = String(b.entregado || '').trim();
    const items = sin ? [] : (b.items || []).filter(it => num_(it.cant) > 0);
    if (!sin && !items.length) throw new Error('No hay productos para dar salida');
    const qty = {}; let parcial = false;
    if (!sin) {
      if (!quien) throw new Error('Falta a quién se entrega el pedido');
      const est = estadoFactura_(fid);
      if (est === 'cancel') throw new Error('La factura está anulada en Odoo');
      if (est === 'draft' && !remi) throw new Error('La factura está en borrador: validala o cargá el N° de nota de remisión');
      const prep = estadoPedido_(fid);
      if (!u.admin && /^Preparado/.test(prep.estado) && prep.por === u.u) throw new Error('Vos preparaste este pedido: la salida la tiene que dar otra persona');
      (b.odoo || []).forEach(x => { const k = String(x.prod || ''); if (k && num_(x.cant) > 0) qty[k] = (qty[k] || 0) + num_(x.cant); });
      const rem = pendientePedido_(fid, prev);
      Object.keys(qty).forEach(k => { if (qty[k] - (rem[k] || 0) > 1e-6) throw new Error('Estás dando salida a más de lo que falta entregar'); });
      parcial = Object.keys(rem).some(k => rem[k] - (qty[k] || 0) > 1e-6);
      if (parcial && !remi) throw new Error('Es una entrega parcial: cargá el N° de nota de remisión');
    }
    const ref = 'FAC-' + fid + (prev.length ? '/' + (prev.length + 1) : '');
    if (items.length) append_('MOVIMIENTOS', items.map(it => row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': fecha, 'ID Odoo': it.id || '', 'Producto': it.producto, 'Tipo': 'Salida', 'Desde': desde,
      'Cantidad': num_(it.cant), 'Referencia': ref, 'Usuario': u.u, 'Comentario': 'Venta ' + (b.numero || 'borrador') + ' · ' + (b.cliente || '') + (remi ? ' · remisión ' + remi : '')
    })));
    // Odoo: valida la entrega del pedido con las cantidades que salieron y deja un comentario de quién la registró
    let odoo = '';
    if (!sin) {
      try {
        const pk = pickingsDeFactura_(fid);
        if (!pk.length) odoo = 'Sin entrega pendiente en Odoo';
        else odoo = 'Validada: ' + pk.map(p => odooValidar_(p.id, qty,
          '🚚 Salida ' + (parcial ? '<b>parcial</b> ' : '') + 'registrada en la app UVTRAP TEAM por <b>' + u.u + '</b> el ' + fecha + ' ' + hora + ' desde ' + desde + '. Entregado a ' + quien + (remi ? '. Nota de remisión ' + remi : '') + (b.com ? '. ' + b.com : '') + '.')).join(', ');
      } catch (e) { odoo = 'ERROR: ' + e.message; }
    }
    append_('LOG_SALIDAS', [[fid, b.numero || '', b.cliente || '', fecha, "'" + hora, sin ? 'Sin salida de mercadería' : parcial ? 'Salida parcial' : 'Salida', sin ? '' : desde, u.u, b.com || '', odoo, remi ? "'" + remi : '', quien, sin ? '' : JSON.stringify(qty)]]);
    if (parcial) append_('LOG_ESTADOS', [[fid, '', u.u, ahora_(), 'Salió una parte: queda saldo por preparar']]);
    return { productos: items.length, odoo, parcial };
  },
  // Deshacer la última salida de un pedido (solo admin): borra el registro y devuelve el stock
  salidaDeshacer: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const fid = String(b.factura || ''); const s = sh_('LOG_SALIDAS'); const t = table_('LOG_SALIDAS');
    const idx = t.r.map((r, i) => String(r[0]) === fid ? i : -1).filter(i => i >= 0); if (!idx.length) throw new Error('No hay salida registrada');
    const i = idx[idx.length - 1];
    const io = t.h.indexOf('Odoo'); if ((io >= 0 && /^Validada/.test(String(t.r[i][io]))) || /Odoo/.test(String(t.r[i][5])))
      throw new Error('La entrega ya está validada en Odoo: para revertirla hay que hacer la devolución en Odoo');
    s.deleteRow(i + 2);
    const refU = 'FAC-' + fid + (idx.length > 1 ? '/' + idx.length : '');
    const m = sh_('MOVIMIENTOS'); const tm = table_('MOVIMIENTOS'); const ir = ci_(tm.h, 'Referencia'), it = ci_(tm.h, 'Tipo');
    for (let k = tm.r.length - 1; k >= 0; k--) if (tm.r[k][it] === 'Salida' && String(tm.r[k][ir]) === refU) m.deleteRow(k + 2);
    return true;
  },

  // ── Órdenes de compra: recibir mercadería (suma stock en la app y valida la recepción en Odoo) ──
  recibir: function (b, u) {
    const po = Number(b.po); if (!po) throw new Error('Falta el pedido');
    const hacia = ['Oficina', 'Depósito', 'Taller'].indexOf(b.hacia) >= 0 ? b.hacia : 'Depósito';
    const items = (b.items || []).filter(it => num_(it.cant) > 0);
    if (!items.length) throw new Error('Cargá al menos una cantidad recibida');
    const fecha = hoy_(), hora = hora_();
    const o = odoo_('purchase.order', 'read', [[po]], { fields: ['name', 'state', 'partner_id'] })[0];
    if (!o) throw new Error('No existe el pedido en Odoo');
    let odoo = '';
    try {
      const qty = {}; items.forEach(it => { const k = Number(it.prod); if (k) qty[k] = (qty[k] || 0) + num_(it.cant); });
      odoo = recibirOdoo_(o, qty, '📦 Mercadería recibida en la app UVTRAP TEAM por <b>' + u.u + '</b> el ' + fecha + ' ' + hora + ' en ' + hacia + ': ' +
        items.map(it => num_(it.cant) + ' × ' + it.nombre).join(', ') + (b.com ? '. ' + b.com : '') + '.');
    } catch (e) { odoo = 'ERROR: ' + e.message; }
    append_('MOVIMIENTOS', items.map(it => row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': fecha, 'ID Odoo': it.prod || '', 'Producto': it.nombre, 'Tipo': 'Entrada', 'Hacia': hacia,
      'Cantidad': num_(it.cant), 'Referencia': o.name, 'Usuario': u.u, 'Comentario': 'Compra ' + o.name + ' · ' + m2o_(o.partner_id)
    })));
    append_('RECEPCIONES', [[fecha, "'" + hora, po, o.name, m2o_(o.partner_id), hacia, u.u, odoo, items.map(it => num_(it.cant) + ' × ' + it.nombre).join('; ') + (b.com ? ' · ' + b.com : '')]]);
    solicitudRecibida_(o.name);
    try { syncCompras_(); } catch (e) { }
    return { odoo, productos: items.length };
  },
  // Pasos de la compra: Jazmín pide el pago, Dany lo marca pagado
  compraEstado: function (b, u) {
    const c = compra_(b.po); const com = String(b.com || '').trim();
    if (b.estado === 'Pago solicitado') {
      const lim = num_(config_('compra_comparar_desde', 500000)); const otra = String(b.otra || '').trim();
      if (num_(c.total) >= lim && !otra) throw new Error('Desde Gs ' + lim + ' hay que comparar: cargá el otro proveedor y su precio');
      compraLog_(c, b.estado, u, [otra ? 'Otra cotización: ' + otra : '', com].filter(Boolean).join(' · '));
      tareaCompra_(c, 'pago', 'Pagar ' + c.name + ' · ' + c.prov + ' · Gs ' + Math.round(num_(c.total)), 'Dany', u);
    } else if (b.estado === 'Pagado') {
      if (!u.admin) throw new Error('Solo el administrador marca el pago');
      compraLog_(c, b.estado, u, com); cerrarTareaCompra_(c.name, 'pago', u.u);
      tareaCompra_(c, 'pedir', 'Pedir al proveedor la factura de ' + c.name + ' · ' + c.prov + ' y subirla en la app', 'Jazmín', u);
    } else throw new Error('Estado desconocido');
    return true;
  },
  // Foto o PDF de la factura del proveedor: queda adjunta en la orden de compra de Odoo y le avisa a Miguel
  compraFactura: function (b, u) {
    const c = compra_(b.po); const mime = String(b.mime || '');
    if (!/^image\/(jpeg|png|webp)$|^application\/pdf$/.test(mime)) throw new Error('Subí una foto o un PDF');
    if (!b.b64 || b.b64.length > 9e6) throw new Error('El archivo falta o pesa demasiado (máximo 6 MB)');
    const nombre = 'Factura ' + c.prov.replace(/[^\wÀ-ÿ .-]/g, '') + ' ' + c.name + (mime === 'application/pdf' ? '.pdf' : mime === 'image/png' ? '.png' : mime === 'image/webp' ? '.webp' : '.jpg');
    const id = odoo_('ir.attachment', 'create', [{ name: nombre, datas_fname: nombre, datas: b.b64, res_model: 'purchase.order', res_id: c.id, mimetype: mime }]);
    odoo_('purchase.order', 'message_post', [[c.id]], { body: '🧾 Factura del proveedor subida desde la app UVTRAP TEAM por <b>' + u.u + '</b>.', message_type: 'comment', subtype: 'mail.mt_note', attachment_ids: [id] });
    compraLog_(c, 'Factura lista', u, String(b.com || '').trim()); cerrarTareaCompra_(c.name, 'pedir', u.u);
    tareaCompra_(c, 'factura', 'Cargar en Odoo la factura de ' + c.name + ' · ' + c.prov, 'Miguel', u);
    return { adjunto: id };
  },

  // ── Tareas (las arma Agente 001 desde los resúmenes de los grupos) ──
  tareaHecha: function (b, u) {
    const t = table_('TAREAS'); const i = t.r.findIndex(r => String(r[0]) === String(b.id)); if (i < 0) throw new Error('No existe la tarea');
    const ie = ci_(t.h, 'Estado'); const abierta = t.r[i][ie] !== 'Hecha';
    if (!abierta && !u.admin) throw new Error('Solo el administrador reabre una tarea');
    const s = sh_('TAREAS');
    s.getRange(i + 2, ie + 1, 1, 3).setValues([abierta ? ['Hecha', u.u, ahora_()] : ['Pendiente', '', '']]);
    return abierta ? 'hecha' : 'reabierta';
  },
  tareaNueva: function (b, u) {
    if (!String(b.tarea || '').trim()) throw new Error('Escribí la tarea');
    ensureTab_('TAREAS', TAREAS_H);
    append_('TAREAS', [[uid_('TA'), ahora_(), b.grupo || '', String(b.tarea).trim(), b.resp || '', b.vence || '', 'Pendiente', '', '', 'app · ' + u.u]]);
    return true;
  },
  tareaBorrar: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const t = table_('TAREAS'); const i = t.r.findIndex(r => String(r[0]) === String(b.id)); if (i < 0) throw new Error('No existe la tarea');
    sh_('TAREAS').deleteRow(i + 2); return true;
  },

  // ── Chapas ANDIAMO ──
  chPedido: function (b, u) {
    if (!b.nombre || !(b.lineas || []).length) throw new Error('Completá nombre y modelos');
    const id = 'CH-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmm');
    const fecha = b.fecha || hoy_();
    const plazo = num_(b.plazo);
    const vence = plazo ? Utilities.formatDate(new Date(new Date(fecha + 'T12:00:00').getTime() + plazo * 864e5), TZ, 'yyyy-MM-dd') : '';
    append_('CHAPAS_LINEAS', b.lineas.map((l, k) => row_('CHAPAS_LINEAS', {
      'ID': id + '-' + (k + 1), 'ID pedido': id, 'Tipo': l.tipo, 'ID Odoo chapa': chapaId_(l.tipo), 'Pedidas': num_(l.cant)
    })));
    const tot = b.lineas.reduce((s, l) => s + num_(l.cant), 0);
    append_('CHAPAS_PEDIDOS', [row_('CHAPAS_PEDIDOS', {
      'ID': id, 'Proveedor': 'ANDIAMO', 'Nombre': b.nombre, 'Total pedidas': tot, 'Fecha pedido': fecha, 'Plazo': plazo || '',
      'Vence': vence, 'Creado por': u.u, 'Creado en': ahora_(), 'Estado': 'Activo', 'Observaciones': b.obs || ''
    })]);
    return id;
  },

  chTanda: function (b, u) {
    const n = num_(b.n), d = num_(b.d), ca = num_(b.ca), ce = num_(b.ce);
    if (!b.pedido || !b.tipo) throw new Error('Falta pedido o tipo');
    if (n + d + ca + ce <= 0) throw new Error('Cargá alguna cantidad');
    const id = uid_('TA'); const fecha = b.fecha || hoy_();
    const stock = n + ce + ca;
    append_('CHAPAS_TANDAS', [row_('CHAPAS_TANDAS', {
      'ID': id, 'ID pedido': b.pedido, 'Fecha': fecha, 'Tipo': b.tipo, 'Quién trajo': b.trajo || '', 'Quién recibió': b.recibio || '',
      'Nuevas': n, 'Defectuosas': d, 'Corregidas pedidos anteriores': ca, 'Corregidas este pedido': ce,
      'Suman al pedido': n + ce, 'Suman al stock taller': stock, 'Observaciones': b.obs || '', 'Registrado por': u.u, 'Registrado en': ahora_()
    })]);
    if (stock > 0) append_('MOVIMIENTOS', [row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': fecha, 'ID Odoo': chapaId_(b.tipo), 'Producto': chapaNombre_(b.tipo), 'Tipo': 'Entrada', 'Hacia': 'Taller',
      'Cantidad': stock, 'Referencia': id, 'Usuario': u.u, 'Comentario': 'Tanda ANDIAMO ' + b.pedido
    })]);
    // si el pedido está unido a su orden de compra, valida la recepción en Odoo con lo que suma al pedido
    const po = poChapas_(b.pedido); let odoo = '';
    if (po && n + ce > 0) {
      const q = {}; q[chapaId_(b.tipo)] = n + ce;
      odoo = recibirChapas_(po, q, '📦 Tanda de chapas recibida en la app UVTRAP TEAM por <b>' + u.u + '</b> el ' + fecha + ': ' + (n + ce) + ' × ' + chapaNombre_(b.tipo) + '.');
      const tt = table_('CHAPAS_TANDAS'); const k = tt.r.findIndex(r => r[0] === id); if (k >= 0) sh_('CHAPAS_TANDAS').getRange(k + 2, ci_(tt.h, 'Odoo') + 1).setValue(odoo);
    }
    return { id, odoo };
  },
  // Une el pedido de chapas con su orden de compra de Odoo; con "previas" valida también lo que ya se había recibido
  chVincular: function (b, u) {
    const t = table_('CHAPAS_PEDIDOS'); const i = t.r.findIndex(r => r[ci_(t.h, 'ID')] === b.id); if (i < 0) throw new Error('No existe el pedido');
    const o = odoo_('purchase.order', 'search_read', [[['name', '=', String(b.po || '').trim().toUpperCase()], ['state', '!=', 'cancel']]], { fields: ['id', 'name', 'partner_id'], limit: 1 })[0];
    if (!o) throw new Error('No encontré esa orden de compra en Odoo');
    if (!/andiamo/i.test(m2o_(o.partner_id))) throw new Error(o.name + ' es de ' + m2o_(o.partner_id) + ', no de Andiamo');
    sh_('CHAPAS_PEDIDOS').getRange(i + 2, ci_(t.h, 'PO Odoo') + 1).setValue(o.name);
    let odoo = '';
    if (b.previas) {
      const tt = table_('CHAPAS_TANDAS'); const c = p => ci_(tt.h, p); const q = {}; const idx = [];
      tt.r.forEach((r, k) => { if (r[c('ID pedido')] === b.id && !r[c('Odoo')] && num_(r[c('Suman al pedido')]) > 0) { const id = chapaId_(r[c('Tipo')]); q[id] = (q[id] || 0) + num_(r[c('Suman al pedido')]); idx.push(k); } });
      if (idx.length) {
        odoo = recibirChapas_(o.name, q, '📦 Tandas de chapas ya recibidas, cargadas desde la app UVTRAP TEAM por <b>' + u.u + '</b>.');
        if (!/^ERROR/.test(odoo)) idx.forEach(k => sh_('CHAPAS_TANDAS').getRange(k + 2, c('Odoo') + 1).setValue(odoo));
      }
    }
    return { po: o.name, odoo };
  },

  chEditTanda: function (b, u) {
    const s = sh_('CHAPAS_TANDAS'); const t = table_('CHAPAS_TANDAS');
    const iId = ci_(t.h, 'ID'); const i = t.r.findIndex(r => r[iId] === b.id);
    if (i < 0) throw new Error('No existe la tanda');
    const r = t.r[i];
    const col = p => ci_(t.h, p);
    const prev = { fecha: r[col('Fecha')], n: r[col('Nuevas')], d: r[col('Defectuosas')], ca: r[col('Corregidas pedidos anteriores')], ce: r[col('Corregidas este pedido')], obs: r[col('Observaciones')] };
    let hist = []; try { hist = JSON.parse(r[col('Historial')] || '[]'); } catch (e) { }
    hist.push({ en: ahora_(), por: u.u, prev: prev });
    const n = num_(b.n), d = num_(b.d), ca = num_(b.ca), ce = num_(b.ce);
    const oldStock = num_(r[col('Suman al stock taller')]);
    const set = (p, v) => s.getRange(i + 2, col(p) + 1).setValue(v);
    set('Fecha', b.fecha || prev.fecha); set('Nuevas', n); set('Defectuosas', d); set('Corregidas pedidos anteriores', ca);
    set('Corregidas este pedido', ce); set('Suman al pedido', n + ce); set('Suman al stock taller', n + ce + ca);
    set('Observaciones', b.obs || ''); set('Última edición', u.u + ' / ' + ahora_()); set('Historial', JSON.stringify(hist));
    const delta = (n + ce + ca) - oldStock;
    if (delta !== 0) append_('MOVIMIENTOS', [row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': b.fecha || prev.fecha, 'ID Odoo': chapaId_(r[col('Tipo')]), 'Producto': chapaNombre_(r[col('Tipo')]),
      'Tipo': 'Ajuste', 'Hacia': 'Taller', 'Cantidad': delta, 'Referencia': b.id, 'Usuario': u.u, 'Comentario': 'Edición de tanda ANDIAMO'
    })]);
    return true;
  },

  chEstado: function (b, u) {
    const s = sh_('CHAPAS_PEDIDOS'); const t = table_('CHAPAS_PEDIDOS');
    const iId = ci_(t.h, 'ID'); const i = t.r.findIndex(r => r[iId] === b.id);
    if (i < 0) throw new Error('No existe el pedido');
    if (b.estado === 'Eliminado' && !u.admin) throw new Error('Solo el administrador puede eliminar');
    const set = (p, v) => s.getRange(i + 2, ci_(t.h, p) + 1).setValue(v);
    set('Estado', b.estado);
    if (b.estado === 'Completado') {
      set('Completado en', hoy_()); set('Completado por', u.u);
      const f = t.r[i][ci_(t.h, 'Fecha pedido')];
      set('Días totales', Math.round((new Date(hoy_() + 'T12:00:00') - new Date(f + 'T12:00:00')) / 864e5));
    }
    return true;
  },

  // Anulación manual de facturas (solo admin) — regla odoo-anulados, capa 2 compartida
  anular: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const s = ensureTab_('FACTURAS_ANULADAS', ['ID factura', 'N° fiscal', 'Cliente', 'Marcada por', 'Fecha', 'Motivo']);
    const t = table_('FACTURAS_ANULADAS'); const i = t.r.findIndex(r => String(r[0]) === String(b.id));
    if (i >= 0) { s.deleteRow(i + 2); return 'restaurada'; }
    append_('FACTURAS_ANULADAS', [[b.id, b.fiscal || '', b.cliente || '', u.u, hoy_(), b.motivo || '']]);
    return 'anulada';
  },

  // Gestión de un registro (cobranza: cheque, no suma, incobrable, comentario). No suma / incobrable: solo admin
  gestion: function (b, u) {
    if (!b.mod || !b.ref) throw new Error('Falta la referencia');
    ensureTab_('GESTION', GESTION_H); ensureTab_('COMENTARIOS', COMENT_H);
    const t = table_('GESTION'); const s = sh_('GESTION');
    const i = t.r.findIndex(r => r[0] === b.mod && String(r[1]) === String(b.ref));
    const prev = i >= 0 ? t.r[i] : [b.mod, b.ref, b.det || '', '', '', '', '', '', ''];
    const yn = v => v ? 'SI' : '';
    const nx = prev.slice(0, 9);
    nx[2] = b.det || prev[2];
    if (b.cheque !== undefined) nx[3] = yn(b.cheque);
    if (b.excluir !== undefined) { if (!u.admin) throw new Error('Solo el administrador marca "no suma"'); nx[4] = yn(b.excluir); }
    if (b.incobrable !== undefined) { if (!u.admin) throw new Error('Solo el administrador marca incobrable'); nx[5] = yn(b.incobrable); }
    if (b.com !== undefined && String(b.com).trim() && String(b.com).trim() !== String(prev[6])) {
      nx[6] = String(b.com).trim();
      append_('COMENTARIOS', [[ahora_(), u.u, b.mod, b.ref, b.det || prev[2], nx[6]]]);
    }
    nx[7] = u.u; nx[8] = ahora_();
    if (i >= 0) s.getRange(i + 2, 1, 1, 9).setValues([nx]); else append_('GESTION', [nx]);
    return true;
  },
  // ── Comisiones: transferencias "a rendir" (solo admin) ──
  comRendir: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const monto = Math.round(num_(b.monto)); if (!b.usuario || !b.fecha || !(monto > 0)) throw new Error('Completá la fecha y un monto mayor a cero');
    ensureTab_('COM_RENDIR', COM_RENDIR_H);
    const t = table_('COM_RENDIR'); const io = ci_(t.h, 'Operación');
    if (b.op && t.r.some(r => String(r[io]) === String(b.op))) throw new Error('Esa operación ya está en la lista');
    append_('COM_RENDIR', [[uid_('CR'), b.usuario, b.fecha, '', b.op || '', monto, b.concepto || 'Carga manual', 'manual', "'" + String(b.fecha).slice(0, 7), '', u.u, b.com || '']]);
    return true;
  },
  comExcluir: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const t = table_('COM_RENDIR'); const i = t.r.findIndex(r => r[0] === b.id); if (i < 0) throw new Error('No existe');
    const ie = ci_(t.h, 'Excluida'); const v = t.r[i][ie] === 'SI' ? '' : 'SI';
    sh_('COM_RENDIR').getRange(i + 2, ie + 1).setValue(v);
    return v;
  },
  comBorrar: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const t = table_('COM_RENDIR'); const i = t.r.findIndex(r => r[0] === b.id); if (i < 0) throw new Error('No existe');
    if (t.r[i][ci_(t.h, 'Origen')] !== 'manual') throw new Error('Solo se borran cargas manuales; las del banco se excluyen');
    sh_('COM_RENDIR').deleteRow(i + 2);
    return true;
  },
  // ── Sueldos y pagos del personal (solo admin carga; cada uno ve lo suyo) ──
  perHaber: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const monto = Math.round(num_(b.monto));
    if (!persona_(b.usuario) || !/^\d{4}-\d{2}$/.test(b.mes || '') || !(monto > 0)) throw new Error('Completá la persona, el mes y un monto mayor a cero');
    if (PER_TIPOS_HAB.indexOf(b.tipo) < 0) throw new Error('Tipo inválido');
    if (b.tipo === 'Salario' && table_('PER_HABERES').r.some(r => r[1] === b.usuario && String(r[2]).slice(0, 7) === b.mes && r[3] === 'Salario')) throw new Error('El salario de ese mes ya está cargado');
    append_('PER_HABERES', [[uid_('PH'), b.usuario, "'" + b.mes, b.tipo, b.concepto || b.tipo, monto, u.u, hoy_(), b.com || '']]);
    return true;
  },
  perPago: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const monto = Math.round(num_(b.monto));
    if (!persona_(b.usuario) || !b.fecha || !/^\d{4}-\d{2}$/.test(b.mes || '') || !(monto > 0)) throw new Error('Completá la persona, la fecha, el mes y un monto mayor a cero');
    if (PER_TIPOS_PAG.indexOf(b.tipo) < 0) throw new Error('Tipo inválido');
    if (b.op && table_('PER_PAGOS').r.some(r => String(r[4]) === String(b.op))) throw new Error('Esa operación ya está en la lista');
    append_('PER_PAGOS', [[uid_('PP'), b.usuario, b.fecha, '', b.op || '', b.tipo, b.concepto || b.tipo, monto, "'" + b.mes, b.medio || '', 'manual', '', u.u, b.com || '']]);
    return true;
  },
  // Corrige tipo, mes o "no contar" de un pago
  perEditar: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    if (PER_TIPOS_PAG.indexOf(b.tipo) < 0 || !/^\d{4}-\d{2}$/.test(b.mes || '')) throw new Error('Revisá el tipo y el mes');
    const t = table_('PER_PAGOS'); const i = t.r.findIndex(r => r[0] === b.id); if (i < 0) throw new Error('No existe');
    const s = sh_('PER_PAGOS');
    s.getRange(i + 2, 6).setValue(b.tipo); s.getRange(i + 2, 9).setValue("'" + b.mes); s.getRange(i + 2, 12).setValue(b.excluida ? 'SI' : '');
    return true;
  },
  perBorrar: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const tab = b.de === 'haber' ? 'PER_HABERES' : 'PER_PAGOS';
    const t = table_(tab); const i = t.r.findIndex(r => r[0] === b.id); if (i < 0) throw new Error('No existe');
    if (tab === 'PER_PAGOS' && t.r[i][10] !== 'manual') throw new Error('Solo se borran cargas manuales; las del banco se marcan "no contar"');
    sh_(tab).deleteRow(i + 2);
    return true;
  },
  // Comentario suelto en cualquier módulo (clientes, proveedores, importaciones, compras, chapas…)
  comentar: function (b, u) {
    if (!b.mod || !b.ref || !String(b.com || '').trim()) throw new Error('Escribí el comentario');
    ensureTab_('COMENTARIOS', COMENT_H);
    append_('COMENTARIOS', [[ahora_(), u.u, b.mod, String(b.ref), b.det || '', String(b.com).trim()]]);
    return true;
  },

  sync: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    return syncCore_();
  },

  imagenes: function (b, u) {
    try { const t = table_('IMAGENES'); const o = {}; t.r.forEach(r => o[r[0]] = r[1]); return o; } catch (e) { return {}; }
  },

  // Crear producto en Odoo (solo admin)
  crearProducto: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    if (!b.nombre) throw new Error('Falta el nombre');
    const ex = odoo_('product.template', 'search_read', [[['name', '=ilike', b.nombre]]], { fields: ['id', 'name'], limit: 1 });
    if (ex.length) return { id: ex[0].id, existe: true };
    let categ = false;
    if (b.categoria) { const c = odoo_('product.category', 'search_read', [[['name', '=', b.categoria]]], { fields: ['id'], limit: 1 }); if (c.length) categ = c[0].id; }
    const vals = { name: b.nombre, type: b.tipo || 'product', sale_ok: b.venta !== false, purchase_ok: true, list_price: Number(b.precio || 0) };
    if (categ) vals.categ_id = categ;
    const tid = odoo_('product.template', 'create', [vals]);
    const pp = odoo_('product.product', 'search_read', [[['product_tmpl_id', '=', tid]]], { fields: ['id'], limit: 1 });
    return { id: pp.length ? pp[0].id : '', template: tid };
  },

  // Solicitud de compra por faltante: crea el presupuesto (borrador) en Odoo con el último proveedor y precio
  // Marca actividades de Odoo como hechas (solo admin): queda registrado en el chatter de la factura
  actividadHecha: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const ids = (b.ids || []).map(Number).filter(Boolean);
    if (!ids.length) throw new Error('Faltan las actividades');
    odoo_('mail.activity', 'action_feedback', [ids], { feedback: b.feedback || ('Marcada como hecha desde la app UVTRAP TEAM por ' + u.u) });
    const t = table_('ACTIVIDADES'); const s = sh_('ACTIVIDADES');
    for (let i = t.r.length - 1; i >= 0; i--) if (ids.indexOf(Number(t.r[i][0])) >= 0) s.deleteRow(i + 2);
    return { hechas: ids.length };
  },

  solicitud: function (b, u) {
    let po = '', prov = b.prov || '', estado = 'Pendiente', com = b.com || '', poId = '';
    if (b.id && num_(b.cant) > 0) {
      try {
        const r = presupuestoOdoo_(Number(b.id), num_(b.cant), u.u);
        po = r.name; poId = r.id; prov = r.prov; estado = 'Presupuesto creado';
        com = (com ? com + ' · ' : '') + 'Borrador en Odoo a Gs ' + r.precio + ' (última compra ' + r.fecha + ')';
      } catch (e) { com = (com ? com + ' · ' : '') + 'No se creó en Odoo: ' + e.message; }
    }
    append_('SOLICITUDES_COMPRA', [row_('SOLICITUDES_COMPRA', {
      'Fecha': hoy_(), 'ID Odoo': b.id || '', 'Producto': b.producto, 'Stock actual': num_(b.actual), 'Stock mínimo': num_(b.min),
      'Cantidad a pedir': num_(b.cant), 'Proveedor': prov, 'Solicitado por': u.u, 'Pedido Odoo (PO)': po, 'Estado': estado, 'Comentario': com
    })]);
    return { po: po, poId: poId, prov: prov, estado: estado, com: com };
  }
};

function presupuestoOdoo_(pid, cant, quien) {
  const l = odoo_('purchase.order.line', 'search_read', [[['product_id', '=', pid], ['order_id.state', 'in', ['purchase', 'done']]]],
    { fields: ['partner_id', 'price_unit', 'product_uom', 'date_order'], order: 'date_order desc, id desc', limit: 1 });
  if (!l.length) throw new Error('el producto no tiene compras anteriores para saber el proveedor');
  const p = odoo_('product.product', 'read', [[pid]], { fields: ['display_name', 'uom_po_id'] })[0];
  const d = new Date(); d.setDate(d.getDate() + 3);
  const id = odoo_('purchase.order', 'create', [{
    partner_id: l[0].partner_id[0], origin: 'App UVTRAP TEAM – ' + quien,
    order_line: [[0, 0, { product_id: pid, name: p.display_name, product_qty: cant, price_unit: l[0].price_unit,
      product_uom: (p.uom_po_id && p.uom_po_id[0]) || l[0].product_uom[0], date_planned: Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd HH:mm:ss') }]]
  }]);
  const po = odoo_('purchase.order', 'read', [[id]], { fields: ['name'] })[0];
  return { id: id, name: po.name, prov: l[0].partner_id[1], precio: l[0].price_unit, fecha: String(l[0].date_order || '').slice(0, 10) };
}

// ═════════════════════════ BANCO ═════════════════════════
function bancoTab_() {
  const s = ss_().getSheetByName('BANCO');
  if (!s || s.getLastColumn() < BANCO_H.length) ensureTab_('BANCO', BANCO_H);
  return sh_('BANCO');
}
// agrega columnas que falten al final de una pestaña
function ensureCols_(name, cols) {
  const s = sh_(name); const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  cols.forEach(c => { if (!h.some(x => x.indexOf(c) === 0)) { s.getRange(1, h.length + 1).setValue(c).setFontWeight('bold'); h.push(c); } });
}
const sinTilde_ = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '');
const normN_ = s => sinTilde_(s).toUpperCase().replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();

// Avisos de Itaú → movimiento. txt: el cuerpo del mail como texto plano de una línea.
const ITAU_L = ['Nro. de operacion:', 'Nro. de comprobante:', 'Fecha y hora de operacion:', 'Cliente Pagador:', 'Nro. de cuenta del pagador:', 'Entidad pagadora:',
  'Moneda y Monto:', 'Nro. de cuenta credito:', 'Nro. comprobante:', 'Cliente Beneficiario:', 'Nro. de cuenta del beneficiario:', 'Entidad beneficiaria:',
  'Concepto de la Transferencia:', 'Estado:', 'Debitado de la cuenta de:', 'Monto debito:', 'Acreditado a la cuenta de:', 'Monto credito:'];
function parseItau_(it) {
  const t = sinTilde_(it.txt).replace(/\s+/g, ' ');
  const pos = ITAU_L.map(l => ({ l: l, i: t.indexOf(l) })).filter(x => x.i >= 0).sort((a, b) => a.i - b.i);
  const v = {};
  pos.forEach((x, k) => { const fin = k + 1 < pos.length ? pos[k + 1].i : Math.min(t.length, x.i + x.l.length + 80); v[x.l] = t.slice(x.i + x.l.length, fin).replace(/\|/g, ' ').replace(/\s+/g, ' ').trim(); });
  const monto = s => { const m = String(s || '').match(/(\d[\d.,]*)/); return m ? Number(m[1].replace(/[.,]/g, '')) : 0; };
  const fh = (v['Fecha y hora de operacion:'] || '').match(/(\d{2})\/(\d{2})\/(\d{4})\s*(\d{2}:\d{2})?/);
  const fecha = fh ? fh[3] + '-' + fh[2] + '-' + fh[1] : String(it.fecha || '').slice(0, 10);
  const hora = fh && fh[4] ? fh[4] : '';
  const titular = normN_(props_().getProperty('BANCO_TITULAR') || 'CARLOS VILLAGRA');
  const esTit = n => { const a = normN_(n); return titular.split(' ').every(w => a.indexOf(w) >= 0); };
  const subj = sinTilde_(it.subj).toLowerCase();
  let o = null;
  if (/recibida/.test(subj) && v['Moneda y Monto:']) {
    o = { tipo: 'Ingreso', monto: monto(v['Moneda y Monto:']), cp: v['Cliente Pagador:'], ent: v['Entidad pagadora:'] || '', con: v['Concepto de la Transferencia:'] || '', comp: v['Nro. comprobante:'] || v['Nro. de operacion:'] || '', aviso: 'Transferencia recibida' };
  } else if (/enviada/.test(subj) && v['Moneda y Monto:']) {
    o = { tipo: 'Egreso', monto: monto(v['Moneda y Monto:']), cp: v['Cliente Beneficiario:'], ent: v['Entidad beneficiaria:'] || '', con: v['Concepto de la Transferencia:'] || '', comp: v['Nro. de operacion:'] || '', aviso: 'Transferencia enviada' };
  } else if (/entre cuentas/.test(subj) && (v['Monto debito:'] || v['Monto credito:'])) {
    const deb = v['Debitado de la cuenta de:'] || '', acr = v['Acreditado a la cuenta de:'] || '';
    const ing = esTit(acr) && !esTit(deb); // si el titular recibe, es ingreso; si no, es pago (regla Itaú: "entre cuentas" = enviada)
    o = { tipo: ing ? 'Ingreso' : 'Egreso', monto: monto(v['Monto debito:'] || v['Monto credito:']), cp: ing ? deb : acr, ent: 'Itaú', con: '', comp: v['Nro. de comprobante:'] || '', aviso: 'Entre cuentas Itaú' };
  }
  if (!o || !o.monto) return null;
  o.comp = String(o.comp).split(' ')[0];
  return { fecha: fecha, hora: hora, tipo: o.tipo, monto: o.monto, cp: normN_(o.cp), ent: o.ent, con: o.con.slice(0, 120), comp: o.comp, aviso: o.aviso };
}
function ingestaBanco_(items) {
  bancoTab_();
  const t = table_('BANCO'); const iM = ci_(t.h, 'Mail ID'), iC = ci_(t.h, 'Comprobante'), iT = ci_(t.h, 'Tipo');
  const ya = {}; t.r.forEach(r => { ya['m:' + r[iM]] = 1; if (r[iC]) ya['c:' + r[iT] + r[iC]] = 1; });
  const rows = [];
  items.forEach(it => {
    if (!it || !it.mid || ya['m:' + it.mid]) return;
    const p = parseItau_(it); ya['m:' + it.mid] = 1;
    if (!p || (p.comp && ya['c:' + p.tipo + p.comp])) return;
    if (p.comp) ya['c:' + p.tipo + p.comp] = 1;
    rows.push(row_('BANCO', {
      'ID': uid_('BK'), 'Fecha': p.fecha, 'Hora': p.hora, 'Tipo': p.tipo, 'Monto': p.monto, 'Contraparte': p.cp, 'Cuenta / Entidad': p.ent,
      'Concepto': p.con, 'Comprobante': p.comp, 'Aviso': p.aviso, 'Origen': 'Itaú (mail)', 'Registrado por': 'Agente 001', 'Mail ID': it.mid
    }));
  });
  rows.sort((a, b) => String(a[1] + a[2]).localeCompare(b[1] + b[2]));
  append_('BANCO', rows);
  return rows.length;
}

// ¿el nombre del responsable aparece en la contraparte del banco? (Jazmín → JAZMIN …; acepta alias de USUARIOS "Nombre en banco")
function nombreBanco_(resp) {
  let alias = '';
  try { const t = table_('USUARIOS'); const i = t.h.findIndex(x => x.indexOf('Nombre en banco') === 0); if (i >= 0) { const r = t.r.find(r => String(r[0]).toLowerCase() === String(resp).toLowerCase()); alias = r ? r[i] : ''; } } catch (e) { }
  return normN_(alias || resp).split(' ').filter(w => w.length > 2);
}
function coincideNombre_(resp, cp) { const w = nombreBanco_(resp); const c = ' ' + normN_(cp) + ' '; return w.length > 0 && w.every(x => c.indexOf(' ' + x + ' ') >= 0 || c.indexOf(' ' + x) >= 0); }
const diasEntre_ = (a, b) => Math.round((new Date(String(b).slice(0, 10) + 'T12:00:00') - new Date(String(a).slice(0, 10) + 'T12:00:00')) / 864e5);

// Grupos de pago pendientes del Taller: semana|responsable → total
function pendTaller_() {
  const t = table_('TALLER_REGISTROS'); const iR = ci_(t.h, 'Responsable'), iS = ci_(t.h, 'Semana'), iP = ci_(t.h, 'Pagado'), iT = ci_(t.h, 'Pago total');
  const g = {}; t.r.forEach(r => { if (r[iP] === 'SI') return; const k = r[iS] + '|' + r[iR]; (g[k] = g[k] || { s: String(r[iS]), r: r[iR], t: 0 }).t += num_(r[iT]); });
  return Object.values(g);
}
function pagarTaller_(semana, resp, o) {
  ensureCols_('TALLER_REGISTROS', ['Comprobante', 'Fecha pago', 'Medio pago']);
  const s = sh_('TALLER_REGISTROS'); const t = table_('TALLER_REGISTROS');
  const iR = ci_(t.h, 'Responsable'), iS = ci_(t.h, 'Semana'), iP = ci_(t.h, 'Pagado'), iT = ci_(t.h, 'Pago total');
  const iCo = ci_(t.h, 'Comprobante'), iF = ci_(t.h, 'Fecha pago'), iMe = ci_(t.h, 'Medio pago');
  let total = 0, n = 0; const fecha = o.fecha || hoy_();
  t.r.forEach((r, i) => {
    if (r[iR] === resp && String(r[iS]) === String(semana) && r[iP] !== 'SI') {
      s.getRange(i + 2, iP + 1).setValue('SI'); s.getRange(i + 2, iCo + 1).setValue(o.comprobante || ''); s.getRange(i + 2, iF + 1).setValue(fecha); s.getRange(i + 2, iMe + 1).setValue(o.medio || '');
      total += num_(r[iT]); n++;
    }
  });
  if (!n) throw new Error('No hay pendientes de ' + resp + ' para la semana ' + semana);
  const pagado = num_(o.monto) > 0 ? num_(o.monto) : total;
  append_('GASTOS', [row_('GASTOS', {
    'ID': uid_('GA'), 'Fecha': fecha, 'Categoría': 'Taller', 'Concepto': 'Pago semanal taller/empaque · semana ' + semana + ' (' + n + ' registros)',
    'Pagado a': resp, 'Monto Gs': pagado, 'Medio': o.medio || '', 'Origen': o.bancoId ? 'Taller (banco)' : (o.manual ? 'Taller (manual)' : 'Taller'), 'Referencia': 'Semana ' + semana,
    'Registrado por': o.por || 'Agente 001', 'Comprobante': o.comprobante || '', 'Comentario': (o.com || '') + (pagado !== total ? ' [calculado ' + total + ']' : '')
  })]);
  if (o.bancoId) marcarBanco_(o.bancoId, 'TALLER · ' + resp + ' · semana ' + semana);
  return { total: pagado, registros: n };
}
function marcarBanco_(id, txt) {
  const t = table_('BANCO'); const i = t.r.findIndex(r => r[ci_(t.h, 'ID')] === id); if (i < 0) return;
  sh_('BANCO').getRange(i + 2, ci_(t.h, 'Conciliado con') + 1).setValue(txt);
}
// Busca en el banco los pagos del Taller: mismo monto, mismo nombre, desde la semana hasta 3 semanas después. Solo concilia si hay un único candidato.
function conciliar_() {
  let t; try { t = table_('BANCO'); } catch (e) { return 0; }
  const iId = ci_(t.h, 'ID'), iF = ci_(t.h, 'Fecha'), iTi = ci_(t.h, 'Tipo'), iMo = ci_(t.h, 'Monto'), iCp = ci_(t.h, 'Contraparte'), iCo = ci_(t.h, 'Comprobante'), iCc = ci_(t.h, 'Conciliado con');
  const libres = t.r.filter(r => r[iTi] === 'Egreso' && !r[iCc]);
  let n = 0; const usados = {};
  pendTaller_().forEach(g => {
    const c = libres.filter(r => !usados[r[iId]] && num_(r[iMo]) === g.t && diasEntre_(g.s, r[iF]) >= -6 && diasEntre_(g.s, r[iF]) <= 21 && coincideNombre_(g.r, r[iCp]));
    if (c.length !== 1) return;
    usados[c[0][iId]] = 1;
    try { pagarTaller_(g.s, g.r, { medio: 'transferencia', comprobante: c[0][iCo], fecha: c[0][iF], bancoId: c[0][iId], por: 'Agente 001 (banco)' }); n++; } catch (e) { }
  });
  return n;
}
// Ingresos del banco que coinciden con el saldo de una factura pendiente (mismo monto, después de la factura)
function bancoFacturas_() {
  let b; try { b = table_('BANCO'); } catch (e) { return []; }
  const p = table_('FACTURAS_PENDIENTES'); if (!p.r.length) return [];
  const iF = ci_(b.h, 'Fecha'), iTi = ci_(b.h, 'Tipo'), iMo = ci_(b.h, 'Monto'), iCp = ci_(b.h, 'Contraparte'), iCo = ci_(b.h, 'Comprobante'), iCon = ci_(b.h, 'Concepto');
  const ing = b.r.filter(r => r[iTi] === 'Ingreso');
  const pF = ci_(p.h, 'Factura'), pS = ci_(p.h, 'Saldo'), pD = ci_(p.h, 'Fecha'), pN = ci_(p.h, 'N° fiscal');
  const out = [];
  p.r.forEach(r => {
    const saldo = Math.round(num_(r[pS])); if (!saldo) return;
    const fis = String(r[pN] || ''); const nro = fis.split('-').pop().replace(/^0+/, '');
    const c = ing.filter(x => Math.round(num_(x[iMo])) === saldo && String(x[iF]) >= String(r[pD]).slice(0, 10));
    const pref = c.find(x => nro && new RegExp('\\b' + nro + '\\b').test(String(x[iCon]))) || c[0];
    if (pref) out.push([r[pF], pref[iF], num_(pref[iMo]), pref[iCp], pref[iCo], c.length]);
  });
  return out;
}

function tarifa_(etapa, producto) {
  const t = table_('TARIFAS'); const iM = ci_(t.h, 'Módulo'), iC = ci_(t.h, 'Concepto'), iV = ci_(t.h, 'Monto');
  const rows = t.r.filter(r => r[iM] === 'Taller');
  const pick = fn => { const r = rows.find(fn); return r ? num_(r[iV]) : 0; };
  if (etapa.indexOf('1') === 0) return pick(r => /reactancia/i.test(r[iC]));
  if (etapa.indexOf('2') === 0) return pick(r => /cableado/i.test(r[iC]));
  if (etapa.indexOf('3') === 0) return /UV15W/i.test(producto) ? pick(r => /UV15W/i.test(r[iC])) : pick(r => /habilitaci/i.test(r[iC]) && !/UV15W/i.test(r[iC]));
  if (etapa.indexOf('4') === 0) return pick(r => /empaque/i.test(r[iC]));
  return 0;
}
function poChapas_(pedido) { const t = table_('CHAPAS_PEDIDOS'); const r = t.r.find(x => x[ci_(t.h, 'ID')] === pedido); return r ? String(r[ci_(t.h, 'PO Odoo')] || '') : ''; }
function recibirChapas_(po, qty, nota) {
  try {
    const o = odoo_('purchase.order', 'search_read', [[['name', '=', po], ['state', '!=', 'cancel']]], { fields: ['id', 'name', 'state'], limit: 1 })[0];
    if (!o) throw new Error('No existe ' + po); return recibirOdoo_(o, qty, nota);
  } catch (e) { return 'ERROR: ' + e.message; }
}
function chapaId_(tipo) { return { 'Blanca': 36, 'Negra': 147, 'Inox': 154, 'UV15': 148 }[tipo] || ''; }
function chapaNombre_(tipo) { return { 'Blanca': 'Chapa para UV30W', 'Negra': 'Chapa para UV30W Negra', 'Inox': 'Chapa para UV30W INOX', 'UV15': 'Chapa para UV15W' }[tipo] || ('Chapa ' + tipo); }
function avanzarOF_(of, cant, final) {
  const s = sh_('TALLER_OF'); const t = table_('TALLER_OF');
  const i = t.r.findIndex(r => r[ci_(t.h, 'OF')] === of); if (i < 0) return;
  if (!final) return; // la OF cuenta trampas terminadas
  const ih = ci_(t.h, 'Cantidad hecha'), ip = ci_(t.h, 'Cantidad planificada'), ie = ci_(t.h, 'Estado');
  const hecha = num_(t.r[i][ih]) + cant;
  s.getRange(i + 2, ih + 1).setValue(hecha);
  if (hecha >= num_(t.r[i][ip])) s.getRange(i + 2, ie + 1).setValue('Terminada');
}

// Ejecutar una vez desde el editor: crea la clave que usa el lector de avisos Itaú (cuenta gastronegocios) y la pestaña BANCO
function configurarBanco() {
  let k = props_().getProperty('BANCO_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); props_().setProperty('BANCO_KEY', k); }
  bancoTab_(); ensureCols_('TALLER_REGISTROS', ['Comprobante', 'Fecha pago', 'Medio pago']);
  Logger.log('BANCO_KEY: ' + k);
}

// Ejecutar una vez desde el editor: crea el código de alta y muestra el valor en el registro
function configurarAlta() {
  const code = String(Math.floor(100000 + Math.random() * 900000));
  props_().setProperty('SETUP_CODE', code);
  salt_();
  users_();
  Logger.log('Código de alta (clave de primer ingreso): ' + code);
}

// ═════════════════════════ ODOO (sincronización) ═════════════════════════
// Propiedades del script: ODOO_URL, ODOO_USER, ODOO_PASS (la tipea Dany), ODOO_DB (opcional: se detecta sola)
const DESDE_FACTURAS = '2025-01-01';

function odooCfg_() {
  const p = props_();
  const url = (p.getProperty('ODOO_URL') || 'https://www.uv-trap.com').replace(/\/$/, '');
  const user = p.getProperty('ODOO_USER') || 'dany022.ia@gmail.com';
  const pass = p.getProperty('ODOO_PASS');
  if (!pass) throw new Error('Falta ODOO_PASS en las propiedades del script');
  let db = p.getProperty('ODOO_DB');
  if (!db) {
    const r = rpc_(url, '/web/database/list', {});
    db = (r || [])[0];
    if (!db) throw new Error('No se pudo detectar la base de Odoo; cargá ODOO_DB');
    p.setProperty('ODOO_DB', db);
  }
  return { url, user, pass, db };
}
function rpc_(url, path, params) {
  const res = UrlFetchApp.fetch(url + path, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ jsonrpc: '2.0', method: 'call', params: params, id: Date.now() })
  });
  const j = JSON.parse(res.getContentText());
  if (j.error) throw new Error('Odoo: ' + ((j.error.data && j.error.data.message) || j.error.message));
  return j.result;
}
let ODOO_UID_ = null;
function odoo_(model, method, args, kwargs) {
  const c = odooCfg_();
  if (!ODOO_UID_) {
    ODOO_UID_ = rpc_(c.url, '/jsonrpc', { service: 'common', method: 'login', args: [c.db, c.user, c.pass] });
    if (!ODOO_UID_) throw new Error('Odoo rechazó el usuario o la clave');
  }
  return rpc_(c.url, '/jsonrpc', { service: 'object', method: 'execute_kw', args: [c.db, ODOO_UID_, c.pass, model, method, args, kwargs || {}] });
}
function sread_(model, domain, fields, order, limit) {
  const out = []; const page = 500; let off = 0;
  while (true) {
    const r = odoo_(model, 'search_read', [domain], { fields: fields, order: order || 'id asc', limit: page, offset: off });
    out.push.apply(out, r); off += page;
    if (r.length < page || (limit && out.length >= limit)) break;
  }
  return out;
}
const m2o_ = v => Array.isArray(v) ? v[1] : '';
const m2oId_ = v => Array.isArray(v) ? v[0] : '';
const val_ = v => (v === false || v === null || v === undefined) ? '' : v;
function fiscal_(inv) {
  const c = [inv.l10n_latam_document_number, inv.numeracion].find(x => x && String(x).toLowerCase() !== 'false');
  return c || inv.number || '';
}
function writeTab_(name, rows) {
  const s = sh_(name);
  const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  return rows.length;
}
function ensureTab_(name, headers) {
  let s = ss_().getSheetByName(name);
  if (!s) { s = ss_().insertSheet(name); }
  s.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#ececff');
  s.setFrozenRows(1);
  return s;
}
function logSync_(origen, tab, filas, res) {
  try { append_('SYNC_LOG', [[ahora_(), origen, tab, filas, res]]); } catch (e) { }
}

function sincronizarOdoo() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { return syncCore_(); } finally { lock.releaseLock(); }
}
function corte_() {
  try { const c = table_('CONFIG'); const r = c.r.find(x => x[0] === 'fecha_corte_cobranzas'); return r ? String(r[1]).slice(0, 10) : ''; } catch (e) { return ''; }
}
function syncCore_() {
  try {
    migrar_();
    const base = odooCfg_().url;
    const corte = corte_();
    const hoy = hoy_();
    // ── Facturas de cliente ──
    const fields = ['id', 'number', 'numeracion', 'l10n_latam_document_number', 'partner_id', 'user_id', 'date_invoice', 'date_due', 'amount_total', 'residual', 'state', 'credito', 'refund_invoice_ids', 'origin'];
    let invs;
    try { invs = sread_('account.invoice', [['type', '=', 'out_invoice'], ['state', 'in', ['open', 'paid', 'cancel']], ['date_invoice', '>=', DESDE_FACTURAS]], fields, 'date_invoice asc'); }
    catch (e) { // por si algún campo personalizado no existe
      invs = sread_('account.invoice', [['type', '=', 'out_invoice'], ['state', 'in', ['open', 'paid', 'cancel']], ['date_invoice', '>=', DESDE_FACTURAS]], fields.filter(f => f !== 'l10n_latam_document_number'), 'date_invoice asc');
    }
    const manual = {}; try { const a = table_('FACTURAS_ANULADAS'); a.r.forEach(r => manual[String(r[0])] = true); } catch (e) { }
    const est = { open: 'Abierta', paid: 'Pagada', cancel: 'Cancelada' };
    const link = id => base + '/web#id=' + id + '&model=account.invoice&view_type=form&action=210&menu_id=85';
    const FH = ['ID', 'N° fiscal', 'Número Odoo', 'Cliente', 'ID cliente', 'Vendedor', 'Fecha', 'Vence', 'Total', 'Saldo', 'Estado', 'Tipo (Contado/Crédito)', 'Anulada (auto)', 'Motivo anulación', 'Origen', 'Link Odoo'];
    ensureTab_('FACTURAS', FH);
    const rowsF = invs.map(i => {
      const refund = Array.isArray(i.refund_invoice_ids) && i.refund_invoice_ids.length > 0;
      const anu = refund || i.state === 'cancel';
      return [i.id, fiscal_(i), val_(i.number), m2o_(i.partner_id), m2oId_(i.partner_id), m2o_(i.user_id), val_(i.date_invoice), val_(i.date_due),
        i.amount_total, i.residual, est[i.state] || i.state, i.credito ? 'Crédito' : 'Contado', anu ? 'SI' : 'NO',
        refund ? 'Nota de crédito' : (i.state === 'cancel' ? 'Cancelada en Odoo' : ''), val_(i.origin), link(i.id)];
    });
    logSync_('Odoo', 'FACTURAS', writeTab_('FACTURAS', rowsF), 'ok');

    // ── Pendientes (contado / crédito) ──
    const ok = r => r[12] !== 'SI' && !manual[String(r[0])];
    const pend = rowsF.filter(r => r[10] === 'Abierta' && Number(r[9]) > 0 && ok(r)).map(r => {
      const venc = r[7] || r[6];
      const dias = Math.round((new Date(hoy + 'T12:00:00') - new Date(venc + 'T12:00:00')) / 864e5);
      return [r[2], r[1], r[3], r[5], r[6], venc, dias, r[11], r[8], r[9], r[15]];
    });
    logSync_('Odoo', 'FACTURAS_PENDIENTES', writeTab_('FACTURAS_PENDIENTES', pend), 'ok');

    // ── Reglas del gerente: borradores, actividades vencidas y comentarios de Odoo ──
    const sinHtml = s => String(val_(s)).replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/[ \t]+/g, ' ').replace(/\s*\n\s*/g, '\n').trim();
    try {
      const dr = sread_('account.invoice', [['type', '=', 'out_invoice'], ['state', '=', 'draft']], ['id', 'partner_id', 'user_id', 'amount_total', 'date_invoice', 'create_date', 'origin'], 'id desc', 200);
      ensureTab_('FACTURAS_BORRADOR', ['ID', 'Cliente', 'Vendedor', 'Fecha', 'Creada', 'Total', 'Origen', 'Días en borrador', 'Link Odoo']);
      logSync_('Odoo', 'FACTURAS_BORRADOR', writeTab_('FACTURAS_BORRADOR', dr.map(i => {
        const cr = String(val_(i.create_date)).slice(0, 10);
        return [i.id, m2o_(i.partner_id), m2o_(i.user_id), val_(i.date_invoice), cr, i.amount_total, val_(i.origin), cr ? Math.round((new Date(hoy + 'T12:00:00') - new Date(cr + 'T12:00:00')) / 864e5) : '', link(i.id)];
      })), 'ok');
    } catch (e) { logSync_('Odoo', 'FACTURAS_BORRADOR', 0, 'ERROR: ' + e.message); }
    try {
      const lim = Utilities.formatDate(new Date(Date.now() + 7 * 864e5), TZ, 'yyyy-MM-dd');
      const ac = sread_('mail.activity', [['res_model', '=', 'account.invoice'], ['date_deadline', '<=', lim]], ['id', 'res_id', 'res_name', 'activity_type_id', 'summary', 'note', 'date_deadline', 'user_id'], 'date_deadline asc', 300);
      const num = {}; invs.forEach(i => num[i.id] = fiscal_(i) || val_(i.number));
      ensureTab_('ACTIVIDADES', ['ID', 'Factura', 'ID factura', 'Tipo', 'Resumen', 'Nota', 'Vence', 'Responsable', 'Estado', 'Link Odoo']);
      logSync_('Odoo', 'ACTIVIDADES', writeTab_('ACTIVIDADES', ac.map(a => {
        const d = val_(a.date_deadline); const est = d < hoy ? 'Vencida' : d === hoy ? 'Hoy' : 'Próxima';
        return [a.id, num[a.res_id] || val_(a.res_name), a.res_id, m2o_(a.activity_type_id), sinHtml(a.summary), sinHtml(a.note).slice(0, 300), d, m2o_(a.user_id), est, link(a.res_id)];
      })), 'ok');
    } catch (e) { logSync_('Odoo', 'ACTIVIDADES', 0, 'ERROR: ' + e.message); }
    try {
      const abiertas = rowsF.filter(r => r[10] === 'Abierta' && Number(r[9]) > 0 && ok(r)); const nro = {}; abiertas.forEach(r => nro[r[0]] = r[2]);
      const idsA = abiertas.map(r => r[0]); const ult = {};
      for (let i = 0; i < idsA.length; i += 150) {
        sread_('mail.message', [['model', '=', 'account.invoice'], ['res_id', 'in', idsA.slice(i, i + 150)], ['message_type', 'in', ['comment', 'email']]], ['res_id', 'body', 'author_id', 'date'], 'date desc', 2000)
          .forEach(m => { const t = sinHtml(m.body); if (t && !ult[m.res_id]) ult[m.res_id] = [nro[m.res_id], m.res_id, val_(m.date), m2o_(m.author_id), t.slice(0, 400)]; });
      }
      ensureTab_('CHATTER', ['Factura', 'ID factura', 'Fecha', 'Autor', 'Comentario']);
      logSync_('Odoo', 'CHATTER', writeTab_('CHATTER', Object.values(ult)), 'ok');
    } catch (e) { logSync_('Odoo', 'CHATTER', 0, 'ERROR: ' + e.message); }

    // ── Clientes ──
    const cli = {};
    rowsF.filter(ok).forEach(r => {
      const k = r[4]; if (!k) return;
      const c = cli[k] || (cli[k] = { n: r[3], deuda: 0, ult: '', monto: 0, fac: '', link: '' });
      if (r[10] === 'Abierta' && (!corte || r[6] >= corte)) c.deuda += Number(r[9]) || 0;
      if (r[6] >= c.ult) { c.ult = r[6]; c.monto = r[8]; c.fac = r[1]; c.link = r[15]; }
    });
    const ids = Object.keys(cli).map(Number);
    const tel = {};
    for (let i = 0; i < ids.length; i += 200) {
      sread_('res.partner', [['id', 'in', ids.slice(i, i + 200)]], ['id', 'name', 'mobile', 'phone', 'child_ids']).forEach(p => tel[p.id] = { t: val_(p.mobile) || val_(p.phone) });
    }
    const rowsC = Object.keys(cli).map(k => {
      const c = cli[k]; const meses = c.ult ? Math.floor((new Date(hoy) - new Date(c.ult)) / (30.44 * 864e5)) : '';
      return [c.n, '', (tel[k] || {}).t || '', Math.round(c.deuda), c.ult, c.monto, c.fac, meses, c.link];
    }).sort((a, b) => String(a[0]).localeCompare(b[0]));
    logSync_('Odoo', 'CLIENTES', writeTab_('CLIENTES', rowsC), 'ok');

    // ── Líneas de factura (para productos más vendidos) ──
    const LH = ['ID factura', 'ID producto', 'Producto', 'Cantidad', 'Subtotal (sin IVA)', 'Total'];
    ensureTab_('FACTURA_LINEAS', LH);
    const lines = sread_('account.invoice.line', [['invoice_id.type', '=', 'out_invoice'], ['invoice_id.state', 'in', ['open', 'paid']], ['invoice_id.date_invoice', '>=', DESDE_FACTURAS]],
      ['invoice_id', 'product_id', 'quantity', 'price_subtotal', 'price_total'], 'id asc');
    const rowsL = lines.filter(l => l.product_id).map(l => [m2oId_(l.invoice_id), m2oId_(l.product_id), m2o_(l.product_id).replace(/^\[[^\]]*\]\s*/, ''), l.quantity, l.price_subtotal, val_(l.price_total) || l.price_subtotal]);
    logSync_('Odoo', 'FACTURA_LINEAS', writeTab_('FACTURA_LINEAS', rowsL), 'ok');

    // ── Proveedores (última factura de compra) ──
    const sup = sread_('account.invoice', [['type', '=', 'in_invoice'], ['state', 'in', ['open', 'paid']]], ['id', 'partner_id', 'date_invoice', 'amount_total'], 'date_invoice desc', 3000);
    const prov = {};
    sup.forEach(i => { const k = m2oId_(i.partner_id); if (k && !prov[k]) prov[k] = i; });
    const pids = Object.keys(prov).map(Number); const pt = {};
    if (pids.length) sread_('res.partner', [['id', 'in', pids]], ['id', 'mobile', 'phone', 'email']).forEach(p => pt[p.id] = val_(p.mobile) || val_(p.phone));
    const rowsP = Object.keys(prov).map(k => { const i = prov[k]; return [m2o_(i.partner_id), '', pt[k] || '', val_(i.date_invoice), i.amount_total, link(i.id)]; })
      .sort((a, b) => String(a[0]).localeCompare(b[0]));
    logSync_('Odoo', 'PROVEEDORES', writeTab_('PROVEEDORES', rowsP), 'ok');

    // ── Ventas y logística: facturas (borrador o validadas) desde la fecha de inicio, con su hora de ingreso ──
    try { syncLogistica_(link); } catch (e) { logSync_('Odoo', 'LOG_PEDIDOS', 0, 'ERROR: ' + e.message); }

    // ── Órdenes de compra abiertas ──
    try { syncCompras_(); } catch (e) { logSync_('Odoo', 'COMPRAS', 0, 'ERROR: ' + e.message); }
    // ── Mercadería recibida directo en Odoo → suma al stock de la app ──
    try { syncRecepciones_(); } catch (e) { logSync_('Odoo', 'RECEPCIONES', 0, 'ERROR: ' + e.message); }
    // ── Comisiones por vendedor (COM_FACTURAS, COM_LINEAS) y "a rendir" desde el banco ──
    try { syncComisiones_(); } catch (e) { logSync_('Odoo', 'COM_FACTURAS', 0, 'ERROR: ' + e.message); }

    props_().setProperty('ULTIMA_SYNC', ahora_());
    try { conciliar_(); } catch (e) { logSync_('Banco', 'CONCILIAR', 0, 'ERROR: ' + e.message); }
    try { if (!props_().getProperty('IMG_SYNC') || props_().getProperty('IMG_SYNC') < hoy) syncImagenes_(); } catch (e) { logSync_('Odoo', 'IMAGENES', 0, 'ERROR: ' + e.message); }
    return { facturas: rowsF.length, pendientes: pend.length, clientes: rowsC.length, proveedores: rowsP.length, lineas: rowsL.length };
  } catch (e) {
    logSync_('Odoo', '-', 0, 'ERROR: ' + e.message); throw e;
  }
}

// Ventas y logística: pedidos = facturas de cliente (borrador o validadas) creadas desde CONFIG logistica_desde
function syncLogistica_(link) {
  let desde = '2026-12-08';
  try { const c = table_('CONFIG'); const r = c.r.find(x => x[0] === 'logistica_desde'); if (r && r[1]) desde = String(r[1]).slice(0, 10); } catch (e) { }
  // create_date de Odoo está en UTC: se resta un día de margen y se filtra después en hora local
  const d0 = Utilities.formatDate(new Date(new Date(desde + 'T12:00:00Z').getTime() - 864e5), 'UTC', 'yyyy-MM-dd');
  const invs = sread_('account.invoice', [['type', '=', 'out_invoice'], ['state', 'in', ['draft', 'open', 'paid']], ['create_date', '>=', d0 + ' 00:00:00']],
    ['id', 'number', 'numeracion', 'partner_id', 'user_id', 'create_date', 'state', 'amount_total', 'origin', 'refund_invoice_ids'], 'create_date asc');
  const est = { draft: 'Borrador', open: 'Validada', paid: 'Pagada' };
  const P = []; const ids = [];
  invs.forEach(i => {
    if (Array.isArray(i.refund_invoice_ids) && i.refund_invoice_ids.length) return;
    const dt = new Date(String(i.create_date).replace(' ', 'T') + 'Z');
    const f = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd'); if (f < desde) return;
    ids.push(i.id);
    P.push([i.id, i.state === 'draft' ? '' : (fiscal_(i) || val_(i.number)), val_(i.origin), m2o_(i.partner_id), m2o_(i.user_id), f, "'" + Utilities.formatDate(dt, TZ, 'HH:mm'), est[i.state] || i.state, i.amount_total, link(i.id)]);
  });
  ensureTab_('LOG_PEDIDOS', ['ID factura', 'Factura', 'Origen', 'Cliente', 'Vendedor', 'Fecha ingreso', 'Hora ingreso', 'Estado Odoo', 'Total', 'Link Odoo']);
  logSync_('Odoo', 'LOG_PEDIDOS', writeTab_('LOG_PEDIDOS', P), 'ok');
  const L = [];
  for (let k = 0; k < ids.length; k += 150) {
    sread_('account.invoice.line', [['invoice_id', 'in', ids.slice(k, k + 150)]], ['invoice_id', 'product_id', 'name', 'quantity'], 'id asc')
      .forEach(l => L.push([m2oId_(l.invoice_id), m2oId_(l.product_id), (m2o_(l.product_id) || val_(l.name)).replace(/^\[[^\]]*\]\s*/, ''), l.quantity]));
  }
  ensureTab_('LOG_LINEAS', ['ID factura', 'ID producto', 'Producto', 'Cantidad']);
  logSync_('Odoo', 'LOG_LINEAS', writeTab_('LOG_LINEAS', L), 'ok');
  ensureTab_('LOG_SALIDAS', LOG_SAL_H);
  // Entregas validadas directo en Odoo → se registran como salida en la app y descuentan stock desde Depósito
  try {
    const compl = {}, prev = {}, falla = {}, vistas = {};
    table_('LOG_SALIDAS').r.forEach(r => {
      const k = String(r[0]); prev[k] = (prev[k] || 0) + 1; if (!/parcial/i.test(r[5])) compl[k] = 1;
      if (/^(ERROR|Sin entrega)/.test(String(r[9]))) falla[k] = 1; // salió por la app sin validar en Odoo: no volver a descontar
      (String(r[9]).match(/WH\/OUT\/\d+/g) || []).forEach(n => vistas[n] = 1);
    });
    const pend = P.filter(r => !compl[String(r[0])] && !falla[String(r[0])] && r[2] && r[2] !== '—');
    if (pend.length) {
      const porSO = {}; pend.forEach(r => porSO[String(r[2])] = r); const abiertas = {};
      const pk = sread_('stock.picking', [['origin', 'in', Object.keys(porSO)], ['picking_type_code', '=', 'outgoing'], ['state', '!=', 'cancel']],
        ['id', 'name', 'origin', 'state', 'date_done', 'write_uid'], 'id asc');
      pk.forEach(p => { if (p.state !== 'done') abiertas[p.origin] = 1; });
      const S2 = [], M2 = [];
      const done = pk.filter(p => p.state === 'done' && !vistas[p.name]);
      done.forEach((p, ix) => {
        const r = porSO[String(p.origin)]; if (!r) return; const k = String(r[0]); prev[k] = (prev[k] || 0) + 1;
        const parcial = abiertas[p.origin] || done.slice(ix + 1).some(x => x.origin === p.origin);
        const dt = new Date(String(p.date_done).replace(' ', 'T') + 'Z');
        const fe = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd'), ho = Utilities.formatDate(dt, TZ, 'HH:mm'); const det = {};
        const mv = sread_('stock.move', [['picking_id', '=', p.id], ['state', '=', 'done']], ['product_id', 'quantity_done'], 'id asc');
        mv.forEach(m => { const q = num_(m.quantity_done); if (q <= 0) return; det[m2oId_(m.product_id)] = (det[m2oId_(m.product_id)] || 0) + q; M2.push(row_('MOVIMIENTOS', {
          'ID': uid_('MV'), 'Fecha': fe, 'Hora': "'" + ho, 'ID Odoo': m2oId_(m.product_id), 'Producto': m2o_(m.product_id).replace(/^\[[^\]]*\]\s*/, ''), 'Tipo': 'Salida', 'Desde': 'Depósito',
          'Cantidad': q, 'Referencia': 'FAC-' + k + (prev[k] > 1 ? '/' + prev[k] : ''), 'Usuario': 'Odoo', 'Comentario': 'Venta ' + (r[1] || 'borrador') + ' · ' + r[3] + ' · validada en Odoo (' + p.name + ')'
        })); });
        S2.push([k, r[1] || '', r[3], fe, "'" + ho, (parcial ? 'Salida parcial' : 'Salida') + ' (validada en Odoo)', 'Depósito', m2o_(p.write_uid) || 'Odoo', '', p.name, '', '', JSON.stringify(det)]);
      });
      append_('MOVIMIENTOS', M2); append_('LOG_SALIDAS', S2);
      if (S2.length) logSync_('Odoo', 'LOG_SALIDAS', S2.length, 'ok (validadas en Odoo)');
    }
  } catch (e) { logSync_('Odoo', 'LOG_SALIDAS', 0, 'ERROR: ' + e.message); }
}

// Recepciones validadas directo en Odoo → entrada de stock en la app (a Depósito). Las chapas no: entran por sus tandas.
function syncRecepciones_() {
  const desde = String(config_('recepciones_desde', '2026-12-08')).slice(0, 10);
  const vistas = {}, falla = {};
  table_('RECEPCIONES').r.forEach(r => { (String(r[7]).match(/WH\/IN\/\d+/g) || []).forEach(n => vistas[n] = 1); if (/^ERROR/.test(String(r[7]))) falla[String(r[2])] = 1; });
  const pk = sread_('stock.picking', [['picking_type_code', '=', 'incoming'], ['state', '=', 'done'], ['purchase_id', '!=', false], ['date_done', '>=', desde + ' 04:00:00']],
    ['id', 'name', 'purchase_id', 'partner_id', 'date_done', 'write_uid'], 'date_done asc').filter(p => !vistas[p.name] && !falla[String(m2oId_(p.purchase_id))]);
  if (!pk.length) return 0;
  const cat = {}; const tp = table_('PRODUCTOS'); const ii = ci_(tp.h, 'ID Odoo'), iu = ci_(tp.h, 'Usar'); tp.r.forEach(r => { if (r[ii] !== '' && r[iu] !== 'NO') cat[String(r[ii])] = 1; });
  const mvs = sread_('stock.move', [['picking_id', 'in', pk.map(p => p.id)], ['state', '=', 'done']], ['picking_id', 'product_id', 'product_qty'], 'id asc');
  const M = [], R = [];
  pk.forEach(p => {
    const dt = new Date(String(p.date_done).replace(' ', 'T') + 'Z'); const fe = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd'), ho = Utilities.formatDate(dt, TZ, 'HH:mm');
    const po = m2o_(p.purchase_id).split(' ')[0]; const quien = m2o_(p.write_uid) || 'Odoo';
    const ms = mvs.filter(m => m2oId_(m.picking_id) === p.id && num_(m.product_qty) > 0).map(m => ({ id: m2oId_(m.product_id), n: m2o_(m.product_id).replace(/^\[[^\]]*\]\s*/, ''), q: num_(m.product_qty) }));
    ms.filter(m => (cat[String(m.id)] || ALIAS_[m.id]) && CHAPA_IDS.indexOf(Number(m.id)) < 0).forEach(m => M.push(row_('MOVIMIENTOS', {
      'ID': uid_('MV'), 'Fecha': fe, 'Hora': "'" + ho, 'ID Odoo': m.id, 'Producto': m.n, 'Tipo': 'Entrada', 'Hacia': 'Depósito', 'Cantidad': m.q,
      'Referencia': po, 'Usuario': quien, 'Comentario': 'Compra ' + po + ' · ' + m2o_(p.partner_id) + ' · recibida en Odoo (' + p.name + ')' })));
    R.push([fe, "'" + ho, m2oId_(p.purchase_id), po, m2o_(p.partner_id), 'Depósito', quien, 'Recibida en Odoo: ' + p.name, ms.map(m => m.q + ' × ' + m.n).join('; ')]);
    solicitudRecibida_(po);
  });
  append_('MOVIMIENTOS', M); append_('RECEPCIONES', R);
  logSync_('Odoo', 'RECEPCIONES', R.length, 'ok (recibidas en Odoo)');
  return R.length;
}

// Órdenes de compra y pedidos de presupuesto abiertos (presupuestos, o confirmadas con recepción pendiente)
function syncCompras_() {
  const pend = sread_('stock.picking', [['picking_type_code', '=', 'incoming'], ['state', 'not in', ['done', 'cancel']], ['purchase_id', '!=', false]], ['purchase_id'], 'id asc');
  const conRecep = pend.map(p => m2oId_(p.purchase_id)).filter(Boolean);
  const pos = sread_('purchase.order', ['|', '|', ['state', 'in', ['draft', 'sent', 'to approve']], ['id', 'in', conRecep.length ? conRecep : [0]],
    '&', '&', ['state', 'in', ['purchase', 'done']], ['invoice_status', '=', 'to invoice'], ['date_order', '>=', '2026-12-01']], // recibidas a las que falta cargarles la factura
    ['id', 'name', 'partner_id', 'state', 'date_order', 'date_planned', 'amount_total', 'origin'], 'date_order desc');
  const est = { draft: 'Presupuesto', sent: 'Presupuesto enviado', 'to approve': 'Por aprobar', purchase: 'Confirmada · recepción pendiente' };
  const estado = o => ['purchase', 'done'].indexOf(o.state) >= 0 && conRecep.indexOf(o.id) < 0 ? 'Recibida · falta cargar factura' : (est[o.state] || o.state);
  const base = odooCfg_().url;
  const F = pos.map(o => [o.id, o.name, m2o_(o.partner_id), estado(o), String(o.date_order || '').slice(0, 10), String(o.date_planned || '').slice(0, 10),
    o.amount_total, val_(o.origin), base + '/web#id=' + o.id + '&model=purchase.order&view_type=form']);
  ensureTab_('COMPRAS', COMPRAS_H); logSync_('Odoo', 'COMPRAS', writeTab_('COMPRAS', F), 'ok');
  const L = []; const ids = pos.map(o => o.id);
  if (ids.length) sread_('purchase.order.line', [['order_id', 'in', ids]], ['order_id', 'id', 'product_id', 'name', 'product_qty', 'qty_received', 'product_uom', 'price_unit'], 'id asc')
    .forEach(l => L.push([m2oId_(l.order_id), l.id, m2oId_(l.product_id), (m2o_(l.product_id) || val_(l.name)).replace(/^\[[^\]]*\]\s*/, ''), l.product_qty, l.qty_received, m2o_(l.product_uom), l.price_unit]));
  ensureTab_('COMPRAS_LINEAS', COMPRAS_LIN_H); writeTab_('COMPRAS_LINEAS', L);
  ensureTab_('RECEPCIONES', RECEP_H); ensureTab_('RESUMENES', RESUMENES_H); ensureTab_('TAREAS', TAREAS_H);
  // "Cargar la factura" se cierra sola cuando la factura ya está en Odoo
  const tt = table_('TAREAS'); const ab = tt.r.filter(r => r[6] !== 'Hecha' && /^compra:.*:factura$/.test(String(r[9]))).map(r => String(r[9]).split(':')[1]);
  if (ab.length) sread_('purchase.order', [['name', 'in', ab], ['invoice_status', '=', 'invoiced']], ['name']).forEach(o => cerrarTareaCompra_(o.name, 'factura', 'Odoo'));
}

// Entregas pendientes (salidas) del pedido de venta de una factura
function pickingsDeFactura_(fid) {
  const inv = odoo_('account.invoice', 'read', [[Number(fid)]], { fields: ['origin'] })[0];
  const so = inv && val_(inv.origin); if (!so) return [];
  return odoo_('stock.picking', 'search_read', [[['origin', '=', so], ['picking_type_code', '=', 'outgoing'], ['state', 'not in', ['done', 'cancel']]]], { fields: ['id', 'name'] });
}
// Valida una transferencia de Odoo con las cantidades dadas por producto {idProducto: cant} (lo que sobra de la transferencia queda como pendiente)
function odooValidar_(pid, qty, nota) {
  const moves = odoo_('stock.move', 'search_read', [[['picking_id', '=', pid], ['state', 'not in', ['done', 'cancel']]]], { fields: ['id', 'product_id', 'product_uom_qty', 'move_line_ids'] });
  if (!moves.length) throw new Error('La transferencia no tiene productos pendientes');
  const left = Object.assign({}, qty); let any = false;
  moves.forEach(m => {
    const p = m2oId_(m.product_id); const q = Math.min(num_(m.product_uom_qty), Math.max(left[p] || 0, 0)); left[p] = (left[p] || 0) - q;
    if (q > 0) any = true;
    try { odoo_('stock.move', 'write', [[m.id], { quantity_done: q }]); }
    catch (e) { // con varias líneas reservadas se carga en las líneas
      (m.move_line_ids || []).forEach((l, i) => odoo_('stock.move.line', 'write', [[l], { qty_done: i === 0 ? q : 0 }]));
    }
  });
  if (!any) throw new Error('Los productos no coinciden con la transferencia de Odoo');
  let r = odoo_('stock.picking', 'button_validate', [[pid]]);
  for (let k = 0; k < 3 && r && typeof r === 'object' && r.res_model; k++) {
    const ctx = r.context || {}; const m = r.res_model; let w;
    if (m === 'stock.backorder.confirmation' || m === 'stock.immediate.transfer') { w = odoo_(m, 'create', [{ pick_ids: [[4, pid]] }], { context: ctx }); r = odoo_(m, 'process', [[w]], { context: ctx }); }
    else if (m === 'stock.overprocessed.transfer') { w = odoo_(m, 'create', [{ picking_id: pid }], { context: ctx }); r = odoo_(m, 'action_confirm', [[w]], { context: ctx }); }
    else throw new Error('Odoo pidió confirmar ' + m);
  }
  const st = odoo_('stock.picking', 'read', [[pid]], { fields: ['state', 'name'] })[0];
  if (st.state !== 'done') throw new Error(st.name + ' quedó en estado ' + st.state);
  if (nota) odoo_('stock.picking', 'message_post', [[pid]], { body: nota, message_type: 'comment', subtype: 'mail.mt_note' });
  return st.name;
}

// ═════════════════════════ COMISIONES ═════════════════════════
// COM_VENDEDORES: un vendedor por fila (usuario de la app, ID de Odoo, desde cuándo, cómo aparece en el banco).
// Copiado del artefacto "Comisiones Manuel Florentin" el 08/12/2026; desde ahí se actualiza en la app.
const COM_VEND_H = ['Usuario', 'ID Odoo', 'Nombre', 'Desde', 'Nombres en banco', 'Alias en concepto', 'Rendir desde banco desde'];
const COM_FAC_H = ['Usuario', 'ID', 'Número Odoo', 'N° fiscal', 'Fecha', 'Cliente', 'Sin IVA', 'Total', 'Estado', 'Origen', 'Anulada (NC)', 'Saldo', 'Crédito', 'Vence'];
const COM_LIN_H = ['Usuario', 'ID factura', 'ID producto', 'Cantidad', 'Precio', 'Subtotal'];
const COM_RENDIR_H = ['ID', 'Usuario', 'Fecha', 'Hora', 'Operación', 'Monto', 'Concepto', 'Origen', 'Mes', 'Excluida', 'Registrado por', 'Comentario'];
function syncComisiones_() {
  let V; try { V = table_('COM_VENDEDORES'); } catch (e) { return 0; }
  const iu = ci_(V.h, 'Usuario'), ii = ci_(V.h, 'ID Odoo'), id = ci_(V.h, 'Desde'), ib = ci_(V.h, 'Nombres en banco'), ia = ci_(V.h, 'Alias en concepto'), ir = ci_(V.h, 'Rendir desde');
  const vend = V.r.filter(r => r[iu] && r[ii]);
  if (!vend.length) return 0;
  const F = [], L = [];
  vend.forEach(v => {
    const usr = String(v[iu]), sid = Number(v[ii]), desde = String(v[id] || '2026-06-01').slice(0, 10);
    const invs = sread_('account.invoice', [['type', '=', 'out_invoice'], ['user_id', '=', sid], ['state', '!=', 'draft'], ['date_invoice', '>=', desde]],
      ['id', 'number', 'numeracion', 'date_invoice', 'partner_id', 'amount_untaxed', 'amount_total', 'state', 'origin', 'refund_invoice_ids', 'residual', 'credito', 'date_due'], 'date_invoice asc');
    const ncs = sread_('account.invoice', [['type', '=', 'out_refund'], ['name', 'ilike', 'anulaci'], ['date_invoice', '>=', desde]], ['refund_invoice_id'], 'id asc');
    const anul = {}; ncs.forEach(n => { const x = m2oId_(n.refund_invoice_id); if (x) anul[x] = 1; });
    invs.forEach(i => {
      const nc = (Array.isArray(i.refund_invoice_ids) && i.refund_invoice_ids.length > 0) || anul[i.id];
      F.push([usr, i.id, val_(i.number), fiscal_(i), val_(i.date_invoice), m2o_(i.partner_id).replace(/\s+/g, ' ').trim(), i.amount_untaxed, i.amount_total, i.state, val_(i.origin),
        nc ? 'SI' : '', i.residual, i.credito ? 'SI' : '', val_(i.date_due)]);
    });
    const ids = invs.map(i => i.id);
    for (let k = 0; k < ids.length; k += 200) {
      sread_('account.invoice.line', [['invoice_id', 'in', ids.slice(k, k + 200)]], ['invoice_id', 'product_id', 'quantity', 'price_unit', 'price_subtotal'], 'id asc')
        .forEach(l => { if (l.product_id) L.push([usr, m2oId_(l.invoice_id), m2oId_(l.product_id), l.quantity, l.price_unit, l.price_subtotal]); });
    }
  });
  ensureTab_('COM_FACTURAS', COM_FAC_H); logSync_('Odoo', 'COM_FACTURAS', writeTab_('COM_FACTURAS', F), 'ok');
  ensureTab_('COM_LINEAS', COM_LIN_H); logSync_('Odoo', 'COM_LINEAS', writeTab_('COM_LINEAS', L), 'ok');
  // "a rendir" desde el banco: egresos con concepto "a rendir" o "adelanto" (no movilidad) al vendedor o a quien cobra por él
  let n = 0;
  try {
    const B = table_('BANCO'); const bF = ci_(B.h, 'Fecha'), bH = ci_(B.h, 'Hora'), bT = ci_(B.h, 'Tipo'), bM = ci_(B.h, 'Monto'), bC = ci_(B.h, 'Contraparte'), bK = ci_(B.h, 'Concepto'), bO = ci_(B.h, 'Comprobante');
    let R; try { R = table_('COM_RENDIR'); } catch (e) { ensureTab_('COM_RENDIR', COM_RENDIR_H); R = table_('COM_RENDIR'); }
    const io = ci_(R.h, 'Operación'); const ya = {}; R.r.forEach(r => { if (r[io]) ya[String(r[io])] = 1; });
    const rows = [];
    vend.forEach(v => {
      const desde = String(v[ir] || '').slice(0, 10); if (!desde) return;
      const nombres = String(v[ib] || '').split(/[;,]/).map(normN_).filter(Boolean);
      const alias = String(v[ia] || '').split(/[;,]/).map(normN_).filter(Boolean);
      B.r.forEach(r => {
        if (r[bT] !== 'Egreso' || String(r[bF]).slice(0, 10) < desde) return;
        const con = String(r[bK] || ''); if (!/a\s*rendir|adelanto/i.test(con) || /movilidad|mobilidad/i.test(con)) return;
        const cp = ' ' + normN_(r[bC]) + ' ', cn = ' ' + normN_(con) + ' ';
        const ok = nombres.some(x => x.split(' ').every(w => cp.indexOf(' ' + w + ' ') >= 0)) || alias.some(x => cn.indexOf(' ' + x + ' ') >= 0);
        const op = String(r[bO] || ''); if (!ok || !op || ya[op]) return;
        ya[op] = 1; const fe = String(r[bF]).slice(0, 10);
        rows.push([uid_('CR'), String(v[iu]), fe, "'" + String(r[bH] || ''), op, num_(r[bM]), con, 'banco', "'" + fe.slice(0, 7), '', 'Agente 001 (banco)', '']);
      });
    });
    rows.sort((a, b) => String(a[2] + a[3]).localeCompare(b[2] + b[3]));
    append_('COM_RENDIR', rows); n = rows.length;
    if (n) logSync_('Banco', 'COM_RENDIR', n, 'ok');
  } catch (e) { logSync_('Banco', 'COM_RENDIR', 0, 'ERROR: ' + e.message); }
  return F.length;
}

// ═════════════════════════ SUELDOS Y PAGOS DEL PERSONAL ═════════════════════════
// PERSONAL: una fila por persona (usuario de la app, cómo aparece en el banco, sueldo, desde cuándo se controla).
// PER_HABERES: lo que gana cada mes. PER_PAGOS: lo que se le pagó (las transferencias de Itaú entran solas).
// "Extra" (empaques, viajes, reintegros) se muestra pero no se descuenta del sueldo.
const PERSONAL_H = ['Usuario', 'Nombre', 'Nombres en banco', 'Sueldo mensual', 'Desde'];
const PER_HAB_H = ['ID', 'Usuario', 'Mes', 'Tipo', 'Concepto', 'Monto', 'Cargado por', 'Fecha', 'Comentario'];
const PER_PAG_H = ['ID', 'Usuario', 'Fecha', 'Hora', 'Operación', 'Tipo', 'Concepto', 'Monto', 'Mes', 'Medio', 'Origen', 'Excluida', 'Registrado por', 'Comentario'];
const PER_TIPOS_HAB = ['Salario', 'Aguinaldo', 'Otro'];
const PER_TIPOS_PAG = ['Adelanto', 'Salario', 'Aguinaldo', 'Extra'];
const PER_MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
function persona_(u) { return !!u && table_('PERSONAL').r.some(r => r[0] === u); }
function perTipo_(con) {
  const c = normN_(con);
  if (/AGUINALDO/.test(c)) return 'Aguinaldo';
  if (/ADELANTO|ANTICIPO/.test(c)) return 'Adelanto';
  if (/SALARIO|SUELDO|QUINCENA|LIQUIDACION|\bTOTAL\b|^SALDO/.test(c)) return 'Salario';
  return 'Extra';
}
// mes al que corresponde: el que nombra el concepto; si no, un pago de salario de los primeros 7 días es del mes anterior
function perMes_(fecha, con, tipo) {
  const y = Number(fecha.slice(0, 4)), m = Number(fecha.slice(5, 7)), d = Number(fecha.slice(8, 10));
  const c = ' ' + normN_(con) + ' '; const k = PER_MESES.findIndex(x => c.indexOf(' ' + x + ' ') >= 0);
  let n = y * 12 + m - 1;
  if (k >= 0) n = [y - 1, y, y + 1].map(a => a * 12 + k).sort((a, b) => Math.abs(a - n) - Math.abs(b - n))[0];
  else if (tipo === 'Salario' && d <= 7) n--;
  return Math.floor(n / 12) + '-' + ('0' + (n % 12 + 1)).slice(-2);
}
function syncPersonal_() {
  let P; try { P = table_('PERSONAL'); } catch (e) { return 0; }
  const per = P.r.filter(r => r[0] && r[2] && r[4]); if (!per.length) return 0;
  const B = table_('BANCO'); const bF = ci_(B.h, 'Fecha'), bH = ci_(B.h, 'Hora'), bT = ci_(B.h, 'Tipo'), bM = ci_(B.h, 'Monto'), bC = ci_(B.h, 'Contraparte'), bK = ci_(B.h, 'Concepto'), bO = ci_(B.h, 'Comprobante');
  const ya = {}; table_('PER_PAGOS').r.forEach(r => { if (r[4]) ya[String(r[4])] = 1; });
  const rows = [];
  per.forEach(p => {
    const desde = String(p[4]).slice(0, 10); const nombres = String(p[2]).split(/[;,]/).map(normN_).filter(Boolean);
    B.r.forEach(r => {
      const fe = String(r[bF]).slice(0, 10), op = String(r[bO] || ''); if (r[bT] !== 'Egreso' || fe < desde || !op || ya[op]) return;
      const cp = ' ' + normN_(r[bC]) + ' ', con = String(r[bK] || '');
      if (/a\s*rendir/i.test(con) || !nombres.some(x => x.split(' ').every(w => cp.indexOf(' ' + w + ' ') >= 0))) return;
      ya[op] = 1; const tipo = perTipo_(con);
      rows.push([uid_('PP'), p[0], fe, "'" + String(r[bH] || ''), op, tipo, con, num_(r[bM]), "'" + perMes_(fe, con, tipo), 'transferencia', 'banco', '', 'Agente 001 (banco)', '']);
    });
  });
  rows.sort((a, b) => String(a[2] + a[3]).localeCompare(b[2] + b[3]));
  append_('PER_PAGOS', rows);
  if (rows.length) logSync_('Banco', 'PER_PAGOS', rows.length, 'ok');
  return rows.length;
}

// Miniaturas de productos (Odoo image_small) en la pestaña IMAGENES — una vez por día
function syncImagenes_() {
  const ids = {};
  try { const p = table_('PRODUCTOS'); const i = ci_(p.h, 'ID Odoo'); p.r.forEach(r => { if (r[i]) ids[Number(r[i])] = 1; }); } catch (e) { }
  try {
    const l = table_('FACTURA_LINEAS'); const tot = {};
    l.r.forEach(r => tot[r[1]] = (tot[r[1]] || 0) + Number(r[4] || 0));
    Object.keys(tot).sort((a, b) => tot[b] - tot[a]).slice(0, 40).forEach(k => ids[Number(k)] = 1);
  } catch (e) { }
  const list = Object.keys(ids).map(Number).filter(Boolean);
  const rows = [];
  for (let i = 0; i < list.length; i += 40) {
    sread_('product.product', [['id', 'in', list.slice(i, i + 40)]], ['id', 'image_small']).forEach(p => { if (p.image_small) rows.push([p.id, String(p.image_small)]); });
  }
  ensureTab_('IMAGENES', ['ID producto', 'Imagen (base64)']);
  writeTab_('IMAGENES', rows);
  props_().setProperty('IMG_SYNC', hoy_());
  logSync_('Odoo', 'IMAGENES', rows.length, 'ok');
  return rows.length;
}

// Ejecutar una vez desde el editor: sincroniza ahora y deja la sincronización cada 30 minutos
function instalarSync() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sincronizarOdoo').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizarOdoo').timeBased().everyMinutes(30).create();
  Logger.log(JSON.stringify(sincronizarOdoo()));
}
