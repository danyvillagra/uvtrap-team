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
  'FACTURAS_PENDIENTES','PEDIDOS','ENTREGAS','CLIENTES','PROVEEDORES','ST_ORDENES'];
const TABS_ADMIN = ['GASTOS'];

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
  s.getRange(s.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
// arma una fila en el orden de los encabezados a partir de {prefijo: valor}
function row_(name, obj) {
  const h = sh_(name).getRange(1, 1, 1, sh_(name).getLastColumn()).getValues()[0].map(String);
  const r = h.map(() => '');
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
  return t.r.map((r, i) => ({ row: i + 2, u: String(r[iu]), rol: r[ir], admin: r[ia] === 'SI', hash: r[ik], activo: r[iac] !== 'NO', cambiar: r[im] === 'SI', ik: ik + 1, im: im + 1 }));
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
    const u = auth_(b.t);
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { return out_({ ok: true, d: f(b, u) }); } finally { lock.releaseLock(); }
  } catch (err) {
    return out_({ ok: false, e: String(err.message || err) });
  }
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
    try {
      const inf = table_('INFORMES'); const iv = ci_(inf.h, 'Visible para');
      d.INFORMES = { h: inf.h, r: inf.r.filter(r => u.admin || !r[iv] || String(r[iv]).toLowerCase().split(/[,;]\s*/).indexOf(u.u.toLowerCase()) >= 0) };
    } catch (e) { d.INFORMES = { h: [], r: [] }; }
    d.USUARIOS = { h: ['Usuario', 'Rol', 'Admin'], r: users_().filter(x => x.activo).map(x => [x.u, x.rol, x.admin ? 'SI' : 'NO']) };
    d.yo = { u: u.u, rol: u.rol, admin: u.admin };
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

  // Conteo físico por ubicación
  conteo: function (b, u) {
    if (!b.ubicacion) throw new Error('Falta la ubicación');
    const rows = (b.items || []).map(it => {
      const hasCalc = it.calc !== '' && it.calc !== null && it.calc !== undefined;
      const dif = hasCalc ? num_(it.contada) - num_(it.calc) : '';
      if (hasCalc && dif !== 0 && !String(it.com || '').trim()) throw new Error('Falta comentario en ' + it.producto + ' (diferencia ' + dif + ')');
      return row_('CONTEOS', {
        'Fecha': b.fecha || hoy_(), 'ID Odoo': it.id || '', 'Producto': it.producto, 'Ubicación': b.ubicacion,
        'Cantidad contada': num_(it.contada), 'Stock calculado': hasCalc ? num_(it.calc) : '', 'Diferencia': dif,
        'Comentario': it.com || '', 'Cargado por': u.u
      });
    });
    append_('CONTEOS', rows);
    return rows.length;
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

  // Pago semanal (solo admin): marca pagado y genera gasto
  pagar: function (b, u) {
    if (!u.admin) throw new Error('Solo el administrador');
    const s = sh_('TALLER_REGISTROS'); const t = table_('TALLER_REGISTROS');
    const iR = ci_(t.h, 'Responsable'), iS = ci_(t.h, 'Semana'), iP = ci_(t.h, 'Pagado'), iT = ci_(t.h, 'Pago total'), iE = ci_(t.h, 'Etapa');
    let total = 0, n = 0;
    t.r.forEach((r, i) => {
      if (r[iR] === b.responsable && r[iS] === b.semana && r[iP] !== 'SI') {
        s.getRange(i + 2, iP + 1).setValue('SI'); total += num_(r[iT]); n++;
      }
    });
    if (!n) throw new Error('No hay pendientes para esa semana');
    append_('GASTOS', [row_('GASTOS', {
      'ID': uid_('GA'), 'Fecha': hoy_(), 'Categoría': 'Taller', 'Concepto': 'Pago semanal taller/empaque · semana ' + b.semana + ' (' + n + ' registros)',
      'Pagado a': b.responsable, 'Monto Gs': total, 'Medio': b.medio || '', 'Origen': 'Taller', 'Referencia': 'Semana ' + b.semana,
      'Registrado por': u.u, 'Comentario': b.com || ''
    })]);
    return { total: total, registros: n };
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
    return id;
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

  // Solicitud de compra por faltante (Agente 001 la pasa a Odoo)
  solicitud: function (b, u) {
    append_('SOLICITUDES_COMPRA', [row_('SOLICITUDES_COMPRA', {
      'Fecha': hoy_(), 'ID Odoo': b.id || '', 'Producto': b.producto, 'Stock actual': num_(b.actual), 'Stock mínimo': num_(b.min),
      'Cantidad a pedir': num_(b.cant), 'Proveedor': b.prov || '', 'Solicitado por': u.u, 'Estado': 'Pendiente', 'Comentario': b.com || ''
    })]);
    return true;
  }
};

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

// Ejecutar una vez desde el editor: crea el código de alta y muestra el valor en el registro
function configurarAlta() {
  const code = String(Math.floor(100000 + Math.random() * 900000));
  props_().setProperty('SETUP_CODE', code);
  salt_();
  users_();
  Logger.log('Código de alta (clave de primer ingreso): ' + code);
}
