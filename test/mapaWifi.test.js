const assert = require('assert');
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');
const L = require('../js/mapaWifiLogic.js');

const MIN = 60000;
const cfg = L.CFG_DEF;
const T = Date.now();
const SERIE = 'G9Z8ZBFDMYZ6';

/* Documento tal como lo escribe el monitor en clientes/{cliente}/vehiculos/{vehiculo} */
function doc(o) {
  o = Object.assign({ lat: -38.95, lng: -68.05, min: 1, serie: SERIE }, o);
  const num = (v) => (v == null ? { nullValue: null } : { doubleValue: v });
  return { fields: {
    vehiculo: { stringValue: 'PAT123' },
    deviceStatusInfo: { mapValue: { fields: {
      device: { mapValue: { fields: { id: { stringValue: 'PAT123' }, serialNumber: { stringValue: o.serie } } } },
      latitude: num(o.lat), longitude: num(o.lng), speed: num(62), bearing: { integerValue: '90' },
      dateTime: { timestampValue: new Date(T).toISOString() }
    } } },
    posicion: { mapValue: { fields: { fecha: { timestampValue: new Date(T - o.min * MIN).toISOString() }, fuenteUltima: { stringValue: 'go' } } } }
  } };
}

/* ---- lógica ---- */
const p = L.posicionDeDoc(doc());
assert.deepStrictEqual([p.serie, p.lat, p.lng, p.vel, p.rumbo, p.fuente], [SERIE, -38.95, -68.05, 62, 90, 'go']);
assert.strictEqual(p.t, T - MIN, 'usa posicion.fecha, no la hora de escritura');
assert.strictEqual(L.posicionDeDoc(doc({ lat: null })), null);
assert.strictEqual(L.posicionDeDoc(doc({ lat: 0, lng: 0 })), null);
assert.strictEqual(L.posicionDeDoc({ fields: {} }), null);

const go = (o) => Object.assign({ lat: -38.90, lng: -68.00, t: T - 40 * MIN, comunica: false }, o);
assert.deepStrictEqual(L.decidir(go(), p, cfg, T), { tapar: true, vieja: false });
assert.strictEqual(L.decidir(go({ t: T - 2 * MIN }), p, cfg, T), null, 'GO al día');
assert.strictEqual(L.decidir(go({ comunica: true, lat: p.lat, lng: p.lng }), p, cfg, T), null, 'estacionado y comunicando');
assert.ok(L.decidir(go({ comunica: true }), p, cfg, T), 'MyGeotab tarda en darlo por incomunicado');
assert.deepStrictEqual(L.decidir(go({ lat: p.lat, lng: p.lng }), p, cfg, T), { tapar: false, vieja: false });
assert.strictEqual(L.decidir(go(), Object.assign({}, p, { t: T - 20 * MIN }), cfg, T).vieja, true);
assert.strictEqual(L.decidir(go(), Object.assign({}, p, { t: T - 60 * MIN }), cfg, T), null, 'WiFi más vieja que el GO');
assert.strictEqual(L.decidir(go(), Object.assign({}, p, { t: T + 60 * MIN }), cfg, T), null, 'reloj adelantado');
assert.ok(Math.abs(L.distancia({ lat: 0, lng: 0 }, { lat: 0, lng: 1 }) - 111195) < 100);

/* ---- add-in con servicios simulados ---- */
const base = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(base, 'mapaWifi.html'), 'utf8').replace(/<(script|link)[^>]*(><\/script>|>)/g, (m) => (/^<meta/.test(m) ? m : ''));
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function montar(conCfg, firestore) {
  const dom = new JSDOM(html, { runScripts: 'outside-only' });
  const w = dom.window;
  Object.defineProperty(w.document, 'hidden', { value: false });
  const vivos = [];
  const pedidos = [];
  const guardados = [];
  const bounds = [];
  const eventos = {};
  const estado = { comunica: false, min: 40 };
  const el = (tipo, args) => { const x = { tipo, args, change() { return x; }, attach() { return x; }, remove() { vivos.splice(vivos.indexOf(x), 1); } }; vivos.push(x); return x; };
  const devices = [{ id: 'b110', name: 'G9', licensePlate: 'PAT123', serialNumber: SERIE }, { id: 'b2', name: 'OTRO', licensePlate: 'AA1', serialNumber: 'G9OTRO' }];
  const handle = (m, q) => {
    if (m === 'Add') { guardados.push(q.entity); return 'aCfg'; }
    if (q.typeName === 'AddInData') return conCfg ? [{ id: 'aCfg', details: { tipo: 'config', valores: Object.assign({}, cfg, { apiKey: 'k', correo: 'lector@x', clave: 'z', cliente: 'tecpetrolsa' }) } }] : [];
    if (q.typeName === 'Device') return devices;
    if (q.typeName === 'DeviceStatusInfo') return [
      { device: { id: 'b110' }, latitude: -38.90, longitude: -68.00, dateTime: new Date(T - estado.min * MIN).toISOString(), isDeviceCommunicating: estado.comunica },
      { device: { id: 'b2' }, latitude: -38.8, longitude: -68.1, dateTime: new Date(T).toISOString(), isDeviceCommunicating: true },
      { device: { id: 'bOculto' }, latitude: 1, longitude: 1, dateTime: new Date(T).toISOString(), isDeviceCommunicating: false }];
    throw new Error('sin mock ' + m + ' ' + q.typeName);
  };
  w.fetch = async (url, o) => {
    pedidos.push({ url, body: JSON.parse(o.body), auth: o.headers.Authorization });
    const r = url.includes('signInWithPassword') ? { s: 200, j: { idToken: 'TK', expiresIn: '3600' } } : firestore();
    return { ok: r.s < 400, status: r.s, json: async () => r.j };
  };
  w.geotab = { addin: {} };
  ['js/mapaWifiLogic.js', 'js/mapaWifi.js'].forEach((f) => w.eval(fs.readFileSync(path.join(base, f), 'utf8')));
  w.geotab.addin.mapaWifi(w.document.body, {
    api: { call: async (m, q) => handle(m, q), multiCall: async (cs) => cs.map(([m, q]) => handle(m, q)) },
    page: { getFilterState: async () => [{ id: 'g1' }], attach(e, f) { eventos[e] = f; } },
    canvas: { marker: (...a) => el('marker', a), text: (...a) => el('text', a) },
    tooltip: { showAt() {}, hide() {} },
    map: { setBounds(b) { bounds.push(b); } }
  });
  await sleep(40);
  return { w, d: w.document, vivos, pedidos, guardados, bounds, eventos, estado };
}

(async () => {
  let a = await montar(true, () => ({ s: 200, j: [{ document: doc() }, { readTime: 'x' }] }));
  assert.match(a.d.body.textContent, /PAT123/);
  assert.match(a.d.body.textContent, /62 km\/h/);
  assert.deepStrictEqual(a.vivos.map((x) => x.tipo), ['marker', 'marker', 'text'], 'tapa, ícono WiFi y etiqueta');
  assert.strictEqual(a.vivos[0].args[0].lat, -38.90);
  assert.strictEqual(a.vivos[1].args[0].lat, -38.95);
  const q = a.pedidos[1];
  assert.match(q.url, /documents\/clientes\/tecpetrolsa:runQuery$/);
  assert.strictEqual(q.auth, 'Bearer TK');
  assert.deepStrictEqual(q.body.structuredQuery.where.fieldFilter.value.arrayValue.values, [{ stringValue: SERIE }], 'solo pide el que está atrasado');
  a.d.querySelector('[data-id="b110"]').click();
  assert.ok(a.bounds[0].sw.lat < -38.95 && a.bounds[0].ne.lat > -38.95);
  // Vuelve la señal del GO: se saca todo y no se lee más Firestore
  a.estado.comunica = true; a.estado.min = 0;
  const antes = a.pedidos.length;
  a.eventos.filterChange();
  await sleep(40);
  assert.strictEqual(a.vivos.length, 0);
  assert.strictEqual(a.pedidos.length, antes);
  assert.match(a.d.body.textContent, /Ningún vehículo necesita/);
  a.w.close();

  a = await montar(true, () => ({ s: 403, j: [{ error: { message: 'x' } }] }));
  assert.match(a.d.querySelector('[role=alert]').textContent, /reglas de Firestore/);
  a.w.close();

  a = await montar(false, () => { throw new Error('no debería leer'); });
  assert.match(a.d.body.textContent, /Falta cargar/);
  a.d.querySelector('[data-a=cfg]').click();
  a.d.querySelector('[data-a=guardar]').click();
  assert.match(a.d.querySelector('[role=alert]').textContent, /Clave web/);
  assert.strictEqual(a.guardados.length, 0);
  a.w.close();
  console.log('mapaWifi: OK');
})().catch((e) => { console.error(e); process.exit(1); });
