/**
 * Almacén Mente Fria · conexión con Google Sheets
 * Hoja: "Almacén Mente Fria - Registro" (Drive de operaciones@)
 *
 * Solo acepta personas que entraron con su cuenta @mentefria.com
 * y que están dadas de alta y activas en la pestaña Usuarios.
 */

const CLIENT_ID = '80050851690-9jk32k48a2v005mh6rr9h567es0mgsp0.apps.googleusercontent.com'; // paso 3 de la guía
const DOMINIO = 'mentefria.com';

/** Abrir el enlace /exec en el navegador solo sirve para comprobar que está vivo */
function doGet() {
  return json({ ok: true, mensaje: 'Almacén Mente Fria conectado' });
}

/** Todo lo que manda la app entra por aquí */
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'Petición inválida' }); }

  const quien = verificar(body.token);
  if (!quien.ok) return json(quien);

  if (body.accion === 'catalogo') return json(catalogo(quien));
  if (body.accion === 'movimiento') return json(guardarMovimiento(body.mv, quien));
  if (body.accion === 'existencias') return json(existencias());
  if (body.accion === 'series') return json(reservarSeries(body, quien));
  if (body.accion === 'hojaConteo') return json(hojaConteo(body, quien));
  return json({ ok: false, error: 'Acción desconocida' });
}

/** Revisa con Google que el acceso sea real, del dominio y de alguien dado de alta */
function verificar(token) {
  if (!token) return { ok: false, auth: true, error: 'Falta iniciar sesión' };
  const cache = CacheService.getScriptCache();
  const llave = 'tk_' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40);
  let info = cache.get(llave);
  if (info) info = JSON.parse(info);
  else {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token),
      { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return { ok: false, auth: true, error: 'Sesión vencida' };
    info = JSON.parse(r.getContentText());
    const segundos = Number(info.exp) - Math.floor(Date.now() / 1000) - 60;
    if (segundos > 0) cache.put(llave, JSON.stringify(info), Math.min(segundos, 21600));
  }
  if (info.aud !== CLIENT_ID) return { ok: false, auth: true, error: 'Acceso no válido para esta app' };
  if (info.hd !== DOMINIO || String(info.email_verified) !== 'true')
    return { ok: false, auth: true, error: 'Usa tu cuenta @' + DOMINIO };
  if (Number(info.exp) < Date.now() / 1000) return { ok: false, auth: true, error: 'Sesión vencida' };

  const correo = String(info.email).toLowerCase();
  const u = filas('Usuarios').find(r => String(r[0]).trim().toLowerCase() === correo);
  if (!u || !si(u[3])) return { ok: false, error: 'Tu correo no está dado de alta en Usuarios. Pide acceso a Operaciones.' };
  return { ok: true, correo, nombre: u[1] || info.name || correo, almacen: u[2] || '' };
}

function catalogo(quien) {
  const cat = filas('Catalogo').filter(r => r[7] === '' || si(r[7])).map(r => ({
    sku: String(r[0]).trim().toUpperCase(), nom: r[1], pieza: r[2], color: r[3],
    serie: si(r[4]) ? 1 : 0, bar: String(r[5] || ''), min: Number(r[6]) || 0, uni: String(r[8] || 'Pieza')
  }));
  const alms = filas('Almacenes').filter(r => r[1] === '' || si(r[1]));
  const almacenes = alms.map(r => String(r[0]));
  const almInfo = {};
  alms.forEach(r => { almInfo[String(r[0])] = [r[2], r[3] && r[3] !== 'Pendiente' ? r[3] : ''].filter(Boolean).join(' · '); });
  const mapa = {};
  filas('Ordenes').filter(r => !String(r[5]).toLowerCase().startsWith('c')).forEach(r => {
    const k = String(r[0]);
    mapa[k] = mapa[k] || { oc: k, prov: r[1], nota: r[2], lineas: [] };
    mapa[k].lineas.push({ sku: String(r[3]).trim().toUpperCase(), cant: Number(r[4]) || 0 });
  });
  return { ok: true, catalogo: cat, almacenes, almInfo, ordenes: Object.values(mapa), nombre: quien.nombre, almacen: quien.almacen };
}

/** Existencias por SKU y almacén, calculadas directo de Movimientos */
function existencias() {
  const ex = {};
  filas('Movimientos').forEach(r => {
    const sku = String(r[7]).trim().toUpperCase(), alm = String(r[5]), cant = Number(r[10]) || 0;
    if (!sku) return;
    ex[sku] = ex[sku] || {};
    ex[sku][alm] = (ex[sku][alm] || 0) + cant;
  });
  return { ok: true, ex };
}

/** Reserva números de control únicos (MF-000001...) para equipos sin etiqueta */
function reservarSeries(body, quien) {
  const n = Math.max(1, Math.min(200, Math.floor(Number(body.n) || 1)));
  const sku = String(body.sku || '').trim().toUpperCase();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Etiquetas');
    const ultimo = sh.getLastRow() > 1 ? Number(String(sh.getRange(sh.getLastRow(), 1).getValue()).replace(/\D/g, '')) || 0 : 0;
    const ahora = new Date(), series = [], filasNuevas = [];
    for (let i = 1; i <= n; i++) {
      const s = 'MF-' + String(ultimo + i).padStart(6, '0');
      series.push(s);
      filasNuevas.push([s, sku, body.equipo || '', ahora, quien.nombre, quien.correo]);
    }
    sh.getRange(sh.getLastRow() + 1, 1, n, 6).setValues(filasNuevas);
    return { ok: true, series };
  } finally {
    lock.releaseLock();
  }
}

/** Folio consecutivo como en el ERP: ENT-0001, SAL-0001, AJ-0001, CNT-0001 (llamar dentro de un lock) */
function siguienteFolio(pre, hoja, col) {
  const sh = SpreadsheetApp.getActive().getSheetByName(hoja || 'Movimientos');
  const n = sh.getLastRow();
  const vals = n > 1 ? sh.getRange(2, col || 2, n - 1, 1).getValues().flat() : [];
  const re = new RegExp('^' + pre + '-(\\d+)$');
  let max = 0;
  vals.forEach(v => { const m = String(v).match(re); if (m) max = Math.max(max, Number(m[1])); });
  return pre + '-' + String(max + 1).padStart(4, '0');
}
const ESTATUS_STOCK = ['Eventos']; // se lleva como "lugar" para saber qué anda fuera (el taller es el almacén Devoluciones y reparaciones)

/* ================= CONTEOS EN PAPEL ================= */
const TZ = 'America/Mexico_City';
function categoria(pieza) {
  if (pieza === 'Accesorio' || pieza === 'Refacción') return 'Accesorios';
  if (pieza === 'Consumible') return 'Consumibles';
  return 'Equipos';
}

/** Arma la lista de una hoja de conteo y deja registro del folio */
function hojaConteo(body, quien) {
  const alm = String(body.almacen || '');
  const modo = String(body.modo || 'hoy');
  if (!alm) return { ok: false, error: 'Falta el almacén' };
  const cat = catalogo(quien).catalogo;
  let items;
  if (modo === 'hoy') {
    const freq = {};
    filas('Frecuencias').forEach(r => { freq[String(r[0])] = Number(r[1]) || 30; });
    const ultimo = {};
    filas('Conteos').forEach(r => {
      if (String(r[2]) !== alm) return;
      const f = r[1] instanceof Date ? r[1] : new Date(r[1]);
      const k = String(r[3]).toUpperCase();
      if (!isNaN(f) && (!ultimo[k] || f > ultimo[k])) ultimo[k] = f;
    });
    const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
    const orden = { Equipos: 0, Accesorios: 1, Consumibles: 2 };
    items = cat.map(c => {
      const cg = categoria(c.pieza), u = ultimo[c.sku];
      const vence = u ? new Date(u.getTime() + (freq[cg] || 30) * 864e5) : new Date(0);
      return { c, cg, vence };
    }).filter(x => x.vence <= hoy)
      .sort((a, b) => (orden[a.cg] - orden[b.cg]) || (a.vence - b.vence))
      .slice(0, 30).map(x => x.c);
  } else {
    const quiere = { equipos: 'Equipos', accesorios: 'Accesorios', consumibles: 'Consumibles' }[modo];
    items = cat.filter(c => !quiere || categoria(c.pieza) === quiere);
  }
  const ahora = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let folio;
  try {
    folio = siguienteFolio('CNT', 'Hojas_conteo', 1);
    SpreadsheetApp.getActive().getSheetByName('Hojas_conteo')
      .appendRow([folio, ahora, alm, modo, items.map(c => c.sku).join(', '), quien.nombre]);
  } finally { lock.releaseLock(); }
  return { ok: true, folio, fecha: Utilities.formatDate(ahora, TZ, 'dd/MM/yyyy'), items: items.map(c => ({ sku: c.sku, nom: c.nom, pieza: c.pieza, color: c.color, uni: c.uni })) };
}

/** Al marcar "Aprobado" en Conteos, registra el ajuste en Movimientos (una sola vez) */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Conteos' || e.range.getColumn() > 10 || e.range.getLastColumn() < 10) return;
  const movs = e.source.getSheetByName('Movimientos');
  for (let r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
    if (r < 2) continue;
    const v = sh.getRange(r, 1, 1, 12).getValues()[0];
    if (v[9] !== 'Aprobado' || v[11] !== '') continue;
    const dif = Number(v[7]);
    if (!v[3] || v[6] === '' || isNaN(dif)) { sh.getRange(r, 12).setValue('Falta el conteo'); continue; }
    if (dif === 0) { sh.getRange(r, 12).setValue('Sin diferencia'); continue; }
    const ahora = new Date();
    const user = (e.user && e.user.getEmail && e.user.getEmail()) || '';
    const fAj = siguienteFolio('AJ');
    movs.appendRow(['AJ-' + v[0] + '-' + r, fAj, Utilities.formatDate(ahora, TZ, 'yyyy-MM-dd'), Utilities.formatDate(ahora, TZ, 'HH:mm'),
      'AJUSTE', v[2], '', String(v[3]).toUpperCase(), v[4], '', dif, 'Ajuste de conteo', v[0], '', '', 'Conteo aprobado', user, ahora]);
    sh.getRange(r, 12).setValue('Sí · ' + Utilities.formatDate(ahora, TZ, 'dd/MM/yyyy HH:mm'));
  }
}

function guardarMovimiento(mv, quien) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const movs = ss.getSheetByName('Movimientos');
    // Si el teléfono reintenta el mismo movimiento, no se duplica (se reconoce por su clave temporal)
    const n0 = movs.getLastRow();
    const ids = n0 > 1 ? movs.getRange(2, 1, n0 - 1, 2).getValues() : [];
    const ya = ids.find(r => String(r[0]) === mv.folio + '-1');
    if (ya) return { ok: true, repetido: true, folio: ya[1] };

    const folio = siguienteFolio(mv.tipo === 'ENTRADA' ? 'ENT' : 'SAL');
    const alms = filas('Almacenes').map(r => String(r[0]));
    const ahora = new Date();
    const ped = mv.doc ? (mv.doc.ped || '') : '';
    const out = [];
    let n = 0;
    const fila = (alm, l, cant) => out.push([
      mv.folio + '-' + (++n), folio, mv.fecha, mv.hora, mv.tipo, alm, mv.ubicacion || '',
      l.sku, l.equipo, l.serie || '', cant, mv.motivo, mv.referencia || '', ped, mv.destino || mv.origen || '',
      quien.nombre, quien.correo, ahora]);
    mv.lineas.forEach(l => {
      if (mv.tipo === 'ENTRADA') {
        fila(mv.almacen, l, l.cant);
        if (mv.origen && (alms.indexOf(mv.origen) !== -1 || ESTATUS_STOCK.indexOf(mv.origen) !== -1)) fila(mv.origen, l, -l.cant); // regresa de taller o evento
      } else {
        fila(mv.almacen, l, -l.cant);
        if (mv.destino && (alms.indexOf(mv.destino) !== -1 || ESTATUS_STOCK.indexOf(mv.destino) !== -1))
          fila(mv.destino, l, l.cant); // traslado, taller o evento
      }
    });
    if (!out.length) return { ok: false, error: 'Movimiento sin piezas' };
    movs.getRange(n0 + 1, 1, out.length, out[0].length).setValues(out);

    if (mv.tipo === 'ENTRADA') {
      const d = mv.doc || {};
      ss.getSheetByName('Entradas_Docs').appendRow([folio, mv.fecha, mv.referencia || '', mv.almacen,
        d.ped || '', d.fped || '', d.adu || '', d.fac || '', d.guia || '', d.pais || '', d.frac || '',
        (mv.diferencias || []).join(' | '), quien.nombre, quien.correo, d.pi || '']);
    }
    return { ok: true, folio };
  } finally {
    lock.releaseLock();
  }
}

function filas(nombre) {
  const v = SpreadsheetApp.getActive().getSheetByName(nombre).getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0] !== '');
}
function si(x) { return String(x).trim().toLowerCase().startsWith('s'); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Ejecuta esta función una vez desde el editor para dar los permisos (paso 2) */
function probarPermisos() {
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=x', { muteHttpExceptions: true });
  Logger.log(filas('Catalogo').length + ' artículos en el catálogo');
}
