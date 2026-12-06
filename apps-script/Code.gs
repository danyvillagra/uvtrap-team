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
  'GESTION','COMENTARIOS'];
const GESTION_H = ['Módulo', 'Referencia', 'Detalle', 'Cheque', 'No suma', 'Incobrable', 'Comentario', 'Actualizado por', 'Fecha'];
const COMENT_H = ['Fecha', 'Usuario', 'Módulo', 'Referencia', 'Detalle', 'Comentario'];
const TABS_ADMIN = ['GASTOS', 'FACTURA_LINEAS'];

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
    d.USUARIOS = { h: ['Usuario', 'Rol', 'Admin', 'WhatsApp'], r: users_().filter(x => x.activo).map(x => [x.u, x.rol, x.admin ? 'SI' : 'NO', x.wa]) };
    d.yo = { u: u.u, rol: u.rol, admin: u.admin };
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

    props_().setProperty('ULTIMA_SYNC', ahora_());
    try { if (!props_().getProperty('IMG_SYNC') || props_().getProperty('IMG_SYNC') < hoy) syncImagenes_(); } catch (e) { logSync_('Odoo', 'IMAGENES', 0, 'ERROR: ' + e.message); }
    return { facturas: rowsF.length, pendientes: pend.length, clientes: rowsC.length, proveedores: rowsP.length, lineas: rowsL.length };
  } catch (e) {
    logSync_('Odoo', '-', 0, 'ERROR: ' + e.message); throw e;
  }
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
