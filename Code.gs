// BeerPOS - backend. Pegar en Extensiones > Apps Script de una hoja de Google.
// Modo temporal para pruebas con datos ficticios. Poner en false para exigir inicio de sesión.
const MODO_PRUEBA_SIN_LOGIN = true;
const T = {
  Productos: 'ID,Nombre,Categoria,UnidadesPorCaja,Costo,PrecioUnidad,PrecioCaja,Stock,Minimo,Imagen,Activo',
  Ventas: 'ID,Fecha,Cliente,Factura,NIT,RazonSocial,Subtotal,Descuento,Total,Pago,Usuario,Caja,Estado',
  Detalle: 'ID,Venta,Producto,Nombre,Categoria,Presentacion,Cantidad,Unidades,Precio,Costo,Total',
  Movimientos: 'ID,Fecha,Tipo,Producto,Nombre,Unidades,Proveedor,Total,Nota,Usuario',
  Clientes: 'ID,Nombre,Telefono,NIT',
  Proveedores: 'ID,Nombre,Telefono,Direccion',
  Usuarios: 'ID,Nombre,Usuario,Clave,Rol,Activo',
  Cajas: 'ID,Apertura,Usuario,Inicial,Cierre,Esperado,Contado,Diferencia,Estado',
  Config: 'ID,Nombre,Direccion,Telefono,Ancho',
  Logs: 'ID,Fecha,Usuario,Accion,Detalle'
};
const sh = n => SpreadsheetApp.getActive().getSheetByName(n);
const uid = () => 'x' + Utilities.getUuid().slice(0, 8);
const now = () => new Date().toISOString();
const r2 = n => Math.round(n * 100) / 100;
const num = v => { const n = Number(v); if (!isFinite(n) || n < 0) throw Error('Número no válido'); return n; };
const hash = s => 'h' + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'beerpos|' + s, Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
const safe = v => typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : (v === undefined ? '' : v);

function rows(n) {
  const s = sh(n);
  if (!s || !s.getLastRow()) return [];
  const [h, ...d] = s.getDataRange().getValues();
  return d.map((r, i) => h.reduce((o, k, j) => (o[k] = r[j] instanceof Date ? r[j].toISOString() : r[j], o), { _r: i + 2 }))
    .filter(o => o.ID !== '');
}
const line = (n, o) => T[n].split(',').map(k => safe(o[k]));
const add = (n, o) => sh(n).appendRow(line(n, o));
const put = (n, o) => sh(n).getRange(o._r, 1, 1, T[n].split(',').length).setValues([line(n, o)]);
const find = (n, id) => { const x = rows(n).find(o => String(o.ID) === String(id)); if (!x) throw Error('No encontrado en ' + n); return x; };
const log = (u, a, d) => add('Logs', { ID: uid(), Fecha: now(), Usuario: u, Accion: a, Detalle: d });

/** Ejecutar UNA vez desde el editor. La clave inicial aparece en el registro de ejecución. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(T).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (!s.getLastRow()) { s.appendRow(T[n].split(',')); s.setFrozenRows(1); }
  });
  if (!rows('Usuarios').length) {
    const clave = uid();
    add('Usuarios', { ID: uid(), Nombre: 'Administrador', Usuario: 'admin', Clave: hash(clave), Rol: 'Administrador', Activo: 'SI' });
    Logger.log('Usuario: admin  Clave: ' + clave);
  }
  if (!rows('Config').length) add('Config', { ID: 1, Nombre: 'BeerPOS', Direccion: 'La Paz, Bolivia', Telefono: '', Ancho: 80 });
  if (!rows('Productos').length) [['Corona Extra', 'Lager', 24, 9, 14, 310], ['Paceña', 'Lager', 12, 7, 10, 115], ['Huari', 'Lager', 12, 8, 12, 135]]
    .forEach(p => add('Productos', { ID: uid(), Nombre: p[0], Categoria: p[1], UnidadesPorCaja: p[2], Costo: p[3], PrecioUnidad: p[4], PrecioCaja: p[5], Stock: 48, Minimo: 12, Activo: 'SI' }));
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'respaldo'))
    ScriptApp.newTrigger('respaldo').timeBased().everyDays(1).atHour(3).create();
}

/** Para restablecer: escribe una clave nueva, ejecuta restablecerAdmin() y luego borra la clave de aquí. */
const NUEVA_CLAVE_ADMIN = '';
function restablecerAdmin() {
  if (String(NUEVA_CLAVE_ADMIN).length < 8) throw Error('Escribe una clave de 8 o más caracteres en NUEVA_CLAVE_ADMIN');
  const u = rows('Usuarios').find(x => String(x.Usuario).toLowerCase() === 'admin');
  const o = Object.assign(u || { ID: uid(), Nombre: 'Administrador', Usuario: 'admin' }, { Clave: hash(NUEVA_CLAVE_ADMIN), Rol: 'Administrador', Activo: 'SI' });
  u ? put('Usuarios', o) : add('Usuarios', o);
  CacheService.getScriptCache().remove('f_admin');
  Logger.log('Listo. Ingresa con usuario: admin y la clave nueva.');
}
/** Genera una clave aleatoria y crea o restablece el acceso admin.
 * Ejecutar manualmente desde Apps Script. La clave aparece solo en el registro de ejecución.
 * No guarda la clave en este archivo ni en la hoja.
 */
function generarAccesoAdmin() {
  const clave = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const u = rows('Usuarios').find(x => String(x.Usuario).trim().toLowerCase() === 'admin');
  const o = Object.assign(
    u || { ID: uid(), Nombre: 'Administrador', Usuario: 'admin' },
    { Clave: hash(clave), Rol: 'Administrador', Activo: 'SI' }
  );
  if (u) put('Usuarios', o);
  else add('Usuarios', o);
  CacheService.getScriptCache().remove('f_admin');
  Logger.log('Acceso BeerPOS generado. Usuario: admin  Clave temporal: ' + clave);
}

function respaldo() {
  const ss = SpreadsheetApp.getActive();
  DriveApp.getFileById(ss.getId()).makeCopy('Respaldo BeerPOS ' + now().slice(0, 10));
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    if (!e || !e.postData || !e.postData.contents) throw Error('Solicitud vacía');
    const q = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    acquired = true;
    const out = run(q.a, q.d || {}, q.t);
    SpreadsheetApp.flush();
    return json({ ok: true, data: out });
  } catch (err) {
    return json({ ok: false, error: err && err.message ? err.message : 'Error interno' });
  } finally {
    if (acquired) lock.releaseLock();
  }
}
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function run(a, d, t) {
  const cache = CacheService.getScriptCache();
  if (a === 'login') {
    if (MODO_PRUEBA_SIN_LOGIN) {
      const adminUser = rows('Usuarios').find(x => String(x.Usuario).trim().toLowerCase() === 'admin' && x.Activo === 'SI' && x.Rol === 'Administrador');
      if (!adminUser) throw Error('No hay administrador activo. Ejecuta setup() una vez desde Apps Script.');
      const token = Utilities.getUuid();
      cache.put(token, String(adminUser.ID), 21600);
      return { token };
    }
    const usuario = String(d.usuario || '').trim().toLowerCase();
    const key = 'f_' + usuario;
    const fails = Number(cache.get(key) || 0);
    if (fails >= 5) throw Error('Demasiados intentos. Espera 10 minutos');
    const u = rows('Usuarios').find(x => String(x.Usuario).trim().toLowerCase() === usuario && x.Clave === hash(String(d.clave || '')) && x.Activo === 'SI');
    if (!u) {
      cache.put(key, String(fails + 1), 600);
      throw Error('Usuario o clave incorrectos');
    }
    // Un ingreso correcto reinicia el contador de intentos fallidos del usuario.
    cache.remove(key);
    const token = Utilities.getUuid();
    cache.put(token, String(u.ID), 21600);
    log(u.Usuario, 'Ingreso', '');
    return { token };
  }

  const id = t && cache.get(t);
  if (!id) throw Error('SESION');
  const me = find('Usuarios', id);
  if (me.Activo !== 'SI') throw Error('SESION');
  const admin = me.Rol === 'Administrador', u = me.Usuario;
  const soloAdmin = () => { if (!admin) throw Error('Solo el administrador'); };
  const caja = () => rows('Cajas').find(c => c.Estado === 'Abierta');

  if (a === 'load') {
    const hide = list => admin ? list : list.map(x => Object.assign(x, { Costo: 0 }));
    const ventas = rows('Ventas').slice(-1500), ids = new Set(ventas.map(v => String(v.ID)));
    return {
      me: { nombre: me.Nombre, admin }, caja: caja() || null, config: rows('Config')[0],
      productos: hide(rows('Productos')), ventas, detalle: hide(rows('Detalle').filter(x => ids.has(String(x.Venta)))),
      clientes: rows('Clientes'), proveedores: admin ? rows('Proveedores') : [],
      movimientos: admin ? rows('Movimientos').slice(-500) : [], cajas: admin ? rows('Cajas').slice(-200) : [],
      usuarios: admin ? rows('Usuarios').map(x => Object.assign(x, { Clave: '' })) : [],
      logs: admin ? rows('Logs').slice(-200) : []
    };
  }
  if (a === 'abrir') {
    if (caja()) throw Error('Ya hay una caja abierta');
    add('Cajas', { ID: uid(), Apertura: now(), Usuario: u, Inicial: num(d.inicial), Estado: 'Abierta' });
    log(u, 'Apertura de caja', d.inicial);
  } else if (a === 'cerrar') {
    const c = caja(); if (!c) throw Error('No hay caja abierta');
    const efectivo = rows('Ventas').filter(v => String(v.Caja) === String(c.ID) && v.Estado === 'Pagada' && v.Pago === 'Efectivo').reduce((s, v) => s + Number(v.Total), 0);
    c.Cierre = now(); c.Contado = num(d.contado); c.Esperado = r2(Number(c.Inicial) + efectivo);
    c.Diferencia = r2(c.Contado - c.Esperado); c.Estado = 'Cerrada';
    put('Cajas', c); log(u, 'Cierre de caja', 'Diferencia ' + c.Diferencia);
    return { esperado: c.Esperado, diferencia: c.Diferencia };
  } else if (a === 'venta') {
    const c = caja(); if (!c) throw Error('Primero abre la caja');
    if (!d.items || !d.items.length) throw Error('Ticket vacío');
    if (!['Efectivo', 'QR', 'Tarjeta'].includes(d.pago)) throw Error('Forma de pago no válida');
    const factura = d.factura === 'SI';
    if (factura && (!d.nit || !d.razon)) throw Error('Falta NIT o razón social');
    const prods = rows('Productos'), used = {}, id = 'V' + Date.now();
    const det = d.items.map(i => {
      const p = prods.find(x => String(x.ID) === String(i.id) && x.Activo === 'SI');
      const q = num(i.cant), box = i.pres === 'Caja';
      if (!p || !q || q % 1) throw Error('Producto o cantidad no válida');
      const un = q * (box ? Number(p.UnidadesPorCaja) : 1), precio = Number(box ? p.PrecioCaja : p.PrecioUnidad);
      used[p.ID] = (used[p.ID] || 0) + un;
      if (used[p.ID] > p.Stock) throw Error('Stock insuficiente: ' + p.Nombre);
      return { ID: uid(), Venta: id, Producto: p.ID, Nombre: p.Nombre, Categoria: p.Categoria, Presentacion: box ? 'Caja' : 'Unidad', Cantidad: q, Unidades: un, Precio: precio, Costo: r2(Number(p.Costo) * un), Total: r2(precio * q) };
    });
    const sub = r2(det.reduce((s, x) => s + x.Total, 0)), desc = num(d.descuento || 0);
    if (desc > sub) throw Error('Descuento mayor al subtotal');
    prods.filter(p => used[p.ID]).forEach(p => { p.Stock -= used[p.ID]; put('Productos', p); });
    det.forEach(x => add('Detalle', x));
    add('Ventas', { ID: id, Fecha: now(), Cliente: d.cliente || 'Público en general', Factura: factura ? 'SI' : 'NO', NIT: factura ? d.nit : '', RazonSocial: factura ? d.razon : '', Subtotal: sub, Descuento: desc, Total: r2(sub - desc), Pago: d.pago, Usuario: u, Caja: c.ID, Estado: 'Pagada' });
    log(u, 'Venta', id);
    return { id };
  } else if (a === 'anular') {
    soloAdmin();
    const v = find('Ventas', d.id), c = caja();
    if (v.Estado !== 'Pagada') throw Error('La venta ya está anulada');
    if (!c || String(c.ID) !== String(v.Caja)) throw Error('Solo se anulan ventas de la caja abierta');
    rows('Detalle').filter(x => x.Venta === v.ID).forEach(x => { const p = find('Productos', x.Producto); p.Stock += Number(x.Unidades); put('Productos', p); });
    v.Estado = 'Anulada'; put('Ventas', v); log(u, 'Anulación', v.ID);
  } else if (a === 'mov') {
    soloAdmin();
    const p = find('Productos', d.producto), q = num(d.cant);
    if (!q || q % 1) throw Error('Cantidad no válida');
    const un = q * (d.pres === 'Caja' ? Number(p.UnidadesPorCaja) : 1);
    const sale = ['Merma', 'Consumo', 'Devolución a proveedor'].includes(d.tipo);
    p.Stock = Number(p.Stock) + (sale ? -un : un);
    if (p.Stock < 0) throw Error('Stock insuficiente');
    put('Productos', p);
    add('Movimientos', { ID: uid(), Fecha: now(), Tipo: d.tipo, Producto: p.ID, Nombre: p.Nombre, Unidades: sale ? -un : un, Proveedor: d.proveedor, Total: num(d.total || 0), Nota: d.nota, Usuario: u });
    log(u, d.tipo, p.Nombre + ' ' + un);
  } else if (a === 'guardar') {
    const n = d.hoja, o = d.fila;
    if (!['Productos', 'Clientes', 'Proveedores', 'Usuarios', 'Config'].includes(n)) throw Error('No permitido');
    if (n !== 'Clientes') soloAdmin();
    if (!o.Nombre) throw Error('Falta el nombre');
    const old = o.ID ? find(n, o.ID) : null;
    if (old && n === 'Clientes') soloAdmin();
    const x = Object.assign({}, old || { ID: uid() }, o, old ? { ID: old.ID } : {});
    if (n === 'Productos') {
      ['UnidadesPorCaja', 'Costo', 'PrecioUnidad', 'PrecioCaja', 'Minimo'].forEach(k => x[k] = num(x[k]));
      if (!x.UnidadesPorCaja) throw Error('Unidades por caja debe ser mayor a 0');
      x.Stock = old ? old.Stock : 0;
    }
    if (n === 'Usuarios') {
      if (rows(n).some(r => String(r.Usuario).toLowerCase() === String(x.Usuario).toLowerCase() && String(r.ID) !== String(x.ID))) throw Error('Usuario repetido');
      if (old && String(old.ID) === String(me.ID) && (x.Activo !== 'SI' || x.Rol !== 'Administrador')) throw Error('No puedes quitarte el acceso');
      if (o.Clave && String(o.Clave).length < 6) throw Error('Clave de 6 caracteres o más');
      x.Clave = o.Clave ? hash(o.Clave) : (old && old.Clave);
      if (!x.Usuario || !x.Clave) throw Error('Falta usuario o clave');
    }
    old ? put(n, x) : add(n, x);
    log(u, 'Guardar ' + n, x.Nombre);
  } else if (a === 'clave') {
    if (me.Clave !== hash(d.actual)) throw Error('La clave actual no es correcta');
    if (String(d.nueva || '').length < 6) throw Error('La clave nueva debe tener 6 caracteres o más');
    me.Clave = hash(d.nueva); put('Usuarios', me); log(u, 'Cambio de clave', '');
  } else if (a === 'respaldo') {
    soloAdmin(); respaldo(); log(u, 'Respaldo', '');
  } else throw Error('Acción desconocida');
  return {};
}
