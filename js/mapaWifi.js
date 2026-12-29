/* Add-in de mapa de MyGeotab: posición enviada por WiFi cuando el GO está sin señal (Cesetti) */
geotab.addin.mapaWifi = function (elt, service) {
  'use strict';

  var ADDIN_ID = 'a8oHbzDY2RiKxZaQrxcAROQ';
  var MAX_IN = 30;   // tope de valores de un filtro IN de Firestore
  var L = window.MapaWifiLogic;
  var root = elt.querySelector('#mapaWifi') || elt;

  var S = {
    cfg: Object.assign({}, L.CFG_DEF),
    cfgId: null,
    devices: {},
    grupos: '',
    token: null,        // {valor, vence}
    dibujos: {},        // deviceId -> [elementos del canvas]
    filas: [],
    actualizado: null,
    error: null,
    editando: false
  };
  var timer = null;
  var ocupado = false;

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function errMsg(e) { return typeof e === 'string' ? e : (e && e.message) || 'Error desconocido'; }

  /* ---------- MyGeotab ---------- */
  function cargarCfg() {
    return service.api.call('Get', { typeName: 'AddInData', search: { addInId: ADDIN_ID } }).then(function (rs) {
      var r = (rs || []).filter(function (x) { return x.details && x.details.tipo === 'config'; })[0];
      S.cfgId = r ? r.id : null;
      S.cfg = Object.assign({}, L.CFG_DEF, r ? r.details.valores : {});
    });
  }
  function guardarCfg(valores) {
    var entity = { addInId: ADDIN_ID, groups: [{ id: 'GroupCompanyId' }], details: { tipo: 'config', valores: valores } };
    if (S.cfgId) entity.id = S.cfgId;
    return service.api.call(S.cfgId ? 'Set' : 'Add', { typeName: 'AddInData', entity: entity }).then(function (id) {
      if (!S.cfgId) S.cfgId = id;
      S.cfg = valores;
      S.token = null;
    });
  }

  /* Vehículos del filtro del mapa que este usuario puede ver, con el último estado del GO */
  function cargarFlota() {
    return service.page.getFilterState().catch(function () { return []; }).then(function (gs) {
      var grupos = (gs || []).map(function (g) { return { id: g.id }; });
      var clave = JSON.stringify(grupos);
      var busca = grupos.length ? { groups: grupos } : {};
      var pedidos = [['Get', { typeName: 'DeviceStatusInfo', search: { deviceSearch: busca } }]];
      if (clave !== S.grupos || !Object.keys(S.devices).length) {
        pedidos.push(['Get', {
          typeName: 'Device',
          search: Object.assign({ fromDate: new Date().toISOString() }, busca),
          propertySelector: { fields: ['id', 'name', 'licensePlate', 'serialNumber'], isIncluded: true }
        }]);
      }
      return service.api.multiCall(pedidos).then(function (r) {
        if (r[1]) {
          S.devices = {};
          r[1].forEach(function (d) { S.devices[d.id] = d; });
          S.grupos = clave;
        }
        return r[0].filter(function (x) { return S.devices[x.device.id]; });
      });
    });
  }

  /* ---------- Firebase ---------- */
  function pedir(url, opciones) {
    return fetch(url, opciones).then(function (r) {
      return r.json().catch(function () { return {}; }).then(function (j) {
        if (r.ok) return j;
        var e = new Error((j.error && j.error.message) || 'Firebase respondió ' + r.status);
        e.status = r.status;
        throw e;
      });
    });
  }
  function token() {
    if (S.token && S.token.vence > Date.now()) return Promise.resolve(S.token.valor);
    return pedir('https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=' + encodeURIComponent(S.cfg.apiKey), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email: S.cfg.correo, password: S.cfg.clave, returnSecureToken: true })
    }).then(function (j) {
      S.token = { valor: j.idToken, vence: Date.now() + (Number(j.expiresIn) - 300) * 1000 };
      return j.idToken;
    }, function (e) { throw new Error('No se pudo entrar a Firebase: ' + errMsg(e)); });
  }
  /* series de GO -> {serie: posición} */
  function leerPosiciones(series) {
    if (!series.length) return Promise.resolve({});
    var url = 'https://firestore.googleapis.com/v1/projects/' + encodeURIComponent(S.cfg.proyecto) +
      '/databases/(default)/documents/clientes/' + encodeURIComponent(S.cfg.cliente) + ':runQuery';
    var lotes = [];
    for (var i = 0; i < series.length; i += MAX_IN) lotes.push(series.slice(i, i + MAX_IN));
    return token().then(function (tk) {
      return Promise.all(lotes.map(function (lote) {
        return pedir(url, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + tk },
          body: JSON.stringify(L.consulta(lote))
        });
      }));
    }).then(function (rs) {
      var out = {};
      [].concat.apply([], rs).forEach(function (x) {
        var p = x.document && L.posicionDeDoc(x.document);
        if (p && (!out[p.serie] || p.t > out[p.serie].t)) out[p.serie] = p;
      });
      return out;
    }, function (e) {
      if (e.status === 401) S.token = null;
      if (e.status === 403) throw new Error('Las reglas de Firestore no le permiten leer a la cuenta del add-in.');
      throw e;
    });
  }

  /* ---------- Dibujo en el mapa ---------- */
  function svg(contenido) {
    return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="44" height="44" viewBox="0 0 44 44">' + contenido + '</svg>');
  }
  function iconoWifi(f) {
    var color = f.vieja ? '#748faa' : '#d9480f';
    var flecha = f.wifi.vel > 3 && f.wifi.rumbo >= 0
      ? '<path d="M22 1l6 9H16z" fill="' + color + '" transform="rotate(' + Math.round(f.wifi.rumbo) + ' 22 22)"/>' : '';
    return svg(flecha + '<circle cx="22" cy="22" r="13" fill="' + color + '" stroke="#fff" stroke-width="2.5"/>' +
      '<g fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round"><path d="M14.5 20a10.6 10.6 0 0 1 15 0"/><path d="M17.8 23.6a6 6 0 0 1 8.4 0"/></g><circle cx="22" cy="27.5" r="1.9" fill="#fff"/>');
  }
  var ICONO_TAPA = svg('<circle cx="22" cy="22" r="19" fill="#f2f5f7" stroke="#8da4b9" stroke-width="2" stroke-dasharray="4 3"/>' +
    '<path d="M15 15l14 14M29 15L15 29" stroke="#8da4b9" stroke-width="2.5" stroke-linecap="round"/>');

  function marcador(pos, icono, z, info) {
    return service.canvas.marker({ lat: pos.lat, lng: pos.lng }, 44, 44, icono, z)
      .change({ dx: -22, dy: -22 })
      .attach('over', function (e) { service.tooltip.showAt(e, info(), 1); })
      .attach('out', function () { service.tooltip.hide(); });
  }
  function borrar(id) {
    (S.dibujos[id] || []).forEach(function (x) { x.remove(); });
    delete S.dibujos[id];
  }
  function dibujar() {
    Object.keys(S.dibujos).forEach(borrar);
    S.filas.forEach(function (f) {
      var els = [];
      if (f.tapar) {
        els.push(marcador(f.go, ICONO_TAPA, 900, function () {
          return { main: f.nombre + ': posición vieja del GO', secondary: ['Sin señal, último dato ' + L.hace(Date.now() - f.go.t)] };
        }));
      }
      els.push(marcador(f.wifi, iconoWifi(f), 1000, function () {
        return { main: f.nombre + ' · por WiFi', secondary: [detalle(f)] };
      }));
      els.push(service.canvas.text({ lat: f.wifi.lat, lng: f.wifi.lng }, f.nombre + ' · WiFi', 1001)
        .change({ dx: 20, dy: 5, 'font-size': 13, 'font-weight': 700, fill: '#1f2833' }));
      S.dibujos[f.id] = els;
    });
  }

  /* ---------- Panel ---------- */
  function detalle(f) {
    return (f.vieja ? 'Última posición ' : 'Posición ') + L.hace(Date.now() - f.wifi.t) +
      (f.wifi.vel != null && !f.vieja ? ' · ' + Math.round(f.wifi.vel) + ' km/h' : '');
  }
  function configurado() { var c = S.cfg; return !!(c.apiKey && c.correo && c.clave && c.cliente); }

  function pintar() {
    if (S.editando) return;
    var h = '<div class="mw-cab"><h2>Posición WiFi</h2><button type="button" data-a="cfg">Configurar</button></div>';
    if (S.error) h += '<p class="mw-err" role="alert">' + esc(S.error) + '</p>';
    if (!configurado()) h += '<p>Falta cargar la conexión con Firebase. Tocá Configurar.</p>';
    else if (!S.filas.length && S.actualizado) h += '<p>Ningún vehículo necesita la posición por WiFi. Para todos vale la del GO.</p>';
    h += '<ul class="mw-lista">' + S.filas.map(function (f) {
      return '<li><button type="button" data-id="' + esc(f.id) + '"><span class="mw-punto' + (f.vieja ? ' vieja' : '') + '"></span><span><strong>' + esc(f.nombre) + '</strong>' +
        '<small>' + esc(detalle(f)) + '</small><small>' + (f.go.t ? 'Último dato del GO ' + esc(L.hace(Date.now() - f.go.t)) : 'El GO nunca comunicó') + '</small></span></button></li>';
    }).join('') + '</ul>';
    if (S.actualizado) h += '<p class="mw-pie">Actualizado a las ' + new Date(S.actualizado).toLocaleTimeString('es-AR', { hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }) + '</p>';
    root.innerHTML = h;
  }

  var FORM = [
    ['proyecto', 'Proyecto de Firebase', 'text'], ['apiKey', 'Clave web de la API', 'text'],
    ['correo', 'Correo de la cuenta de lectura', 'email'], ['clave', 'Contraseña de esa cuenta', 'password'],
    ['cliente', 'Cliente (igual que en los monitores)', 'text'], ['atrasoMin', 'Atraso del GO para usar WiFi (min)', 'number'],
    ['distanciaM', 'Distancia mínima si el GO comunica (m)', 'number'], ['viejaMin', 'Posición WiFi vieja desde (min)', 'number'],
    ['refrescoSeg', 'Actualizar cada (s, mínimo 15)', 'number']
  ];
  function pintarCfg() {
    S.editando = true;
    root.innerHTML = '<form class="mw-form"><h2>Configuración</h2>' + FORM.map(function (c) {
      return '<label>' + c[1] + '<input name="' + c[0] + '" type="' + c[2] + '"' + (c[2] === 'number' ? ' min="1"' : '') +
        ' autocomplete="off" required value="' + (c[0] === 'clave' ? '' : esc(S.cfg[c[0]])) + '"' + (c[0] === 'clave' && S.cfg.clave ? ' placeholder="Sin cambios"' : '') + '></label>';
    }).join('') + '<p class="mw-pie">Usá una cuenta que solo pueda leer: los usuarios de esta base pueden ver estos datos.</p>' +
      '<p class="mw-err" role="alert" hidden></p><div class="mw-bot"><button type="button" data-a="volver">Cancelar</button><button type="button" class="primario" data-a="guardar">Guardar</button></div></form>';
  }
  /* El iframe del mapa no tiene allow-forms: se guarda con un botón común, sin submit. */
  function guardarForm() {
    var form = root.querySelector('form');
    var aviso = form.querySelector('.mw-err');
    var v = {};
    var falta = null;
    FORM.forEach(function (c) {
      var x = form.elements[c[0]].value.trim();
      if (c[0] === 'clave' && !x) x = S.cfg.clave;
      if (c[2] === 'number') { x = Number(x); if (!(x > 0)) x = ''; }
      if (!x && !falta) falta = c[1];
      v[c[0]] = x;
    });
    if (falta) { aviso.textContent = 'Revisá este dato: ' + falta; aviso.hidden = false; return; }
    v.refrescoSeg = Math.max(15, v.refrescoSeg);
    guardarCfg(v).then(function () { S.editando = false; S.error = null; pintar(); ciclo(); }, function (e) {
      aviso.textContent = 'No se pudo guardar: ' + errMsg(e);
      aviso.hidden = false;
    });
  }
  function centrar(id) {
    var f = S.filas.filter(function (x) { return x.id === id; })[0];
    if (!f) return;
    var m = 0.004;
    service.map.setBounds({ sw: { lat: f.wifi.lat - m, lng: f.wifi.lng - m }, ne: { lat: f.wifi.lat + m, lng: f.wifi.lng + m } });
  }
  root.addEventListener('click', function (e) {
    var b = e.target.closest('button');
    if (!b) return;
    if (b.dataset.id) centrar(b.dataset.id);
    else if (b.dataset.a === 'cfg') pintarCfg();
    else if (b.dataset.a === 'guardar') guardarForm();
    else if (b.dataset.a === 'volver') { S.editando = false; pintar(); }
  });

  /* ---------- Ciclo ---------- */
  function actualizar() {
    return cargarFlota().then(function (estados) {
      var ahora = Date.now();
      var porSerie = {};   // serie -> {dev, go}
      estados.forEach(function (x) {
        var dev = S.devices[x.device.id];
        var t = Date.parse(x.dateTime);
        // MyGeotab usa una fecha futura (2050) en equipos que nunca comunicaron
        var go = { lat: x.latitude, lng: x.longitude, t: t && t < ahora + 86400000 ? t : null, comunica: x.isDeviceCommunicating };
        if (dev.serialNumber && L.esCandidato(go, S.cfg, ahora)) porSerie[dev.serialNumber] = { dev: dev, go: go };
      });
      return leerPosiciones(Object.keys(porSerie)).then(function (pos) {
        S.filas = Object.keys(pos).map(function (serie) {
          var v = porSerie[serie];
          var r = L.decidir(v.go, pos[serie], S.cfg, Date.now());
          return r && { id: v.dev.id, nombre: v.dev.licensePlate || v.dev.name, go: v.go, wifi: pos[serie], tapar: r.tapar, vieja: r.vieja };
        }).filter(Boolean).sort(function (a, b) { return a.nombre.localeCompare(b.nombre); });
        S.actualizado = Date.now();
        S.error = null;
        dibujar();
      });
    });
  }
  function ciclo() {
    clearTimeout(timer);
    if (ocupado) return;
    if (!configurado() || document.hidden) { pintar(); return; }
    ocupado = true;
    actualizar().catch(function (e) { S.error = errMsg(e); }).then(function () {
      ocupado = false;
      pintar();
      timer = setTimeout(ciclo, S.cfg.refrescoSeg * 1000);
    });
  }

  service.page.attach('filterChange', ciclo);
  document.addEventListener('visibilitychange', function () { if (!document.hidden) ciclo(); });

  cargarCfg()
    .catch(function (e) { S.error = 'No se pudo leer la configuración: ' + errMsg(e); })
    .then(ciclo);
};
