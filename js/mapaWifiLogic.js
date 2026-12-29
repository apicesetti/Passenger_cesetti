/* Reglas del add-in de mapa "Posición WiFi" (sin DOM ni red). */
(function (raiz) {
  'use strict';

  var CFG_DEF = {
    proyecto: 'pasajeros-cesetti',
    apiKey: '',
    correo: '',
    clave: '',
    cliente: '',           // el mismo "cliente" configurado en los monitores: clientes/{cliente}/vehiculos
    atrasoMin: 5,          // cuánto más nueva que la del GO tiene que ser la posición WiFi
    distanciaM: 100,       // si el GO figura comunicando, cuánto tiene que haberse alejado
    viejaMin: 15,          // desde cuándo la posición WiFi se dibuja como "última conocida" (detenido, el monitor escribe cada 10 min)
    refrescoSeg: 30
  };

  /* Valor tipado de la API REST de Firestore -> valor de JavaScript */
  function decodificar(v) {
    if (!v || typeof v !== 'object') return null;
    if ('stringValue' in v) return v.stringValue;
    if ('integerValue' in v) return Number(v.integerValue);
    if ('doubleValue' in v) return Number(v.doubleValue);
    if ('booleanValue' in v) return v.booleanValue;
    if ('timestampValue' in v) return v.timestampValue;
    if ('geoPointValue' in v) return v.geoPointValue;
    if ('mapValue' in v) return campos(v.mapValue.fields);
    if ('arrayValue' in v) return (v.arrayValue.values || []).map(decodificar);
    return null;
  }
  function campos(fields) {
    var o = {};
    Object.keys(fields || {}).forEach(function (k) { o[k] = decodificar(fields[k]); });
    return o;
  }

  function numero(v) { return typeof v === 'number' && isFinite(v) ? v : null; }
  function coordValida(lat, lng) {
    return lat != null && lng != null && Math.abs(lat) <= 90 && Math.abs(lng) <= 180 && !(lat === 0 && lng === 0);
  }

  /* Documento de Firestore -> {serie, lat, lng, t, vel, rumbo, fuente}, o null si no trae una posición usable.
     La hora sale de posicion.fecha: deviceStatusInfo.dateTime es la de escritura y sigue avanzando
     aunque la posición sea vieja. */
  function posicionDeDoc(doc) {
    var d = campos(doc && doc.fields);
    var dsi = d.deviceStatusInfo || {};
    var pos = d.posicion || {};
    var lat = numero(dsi.latitude);
    var lng = numero(dsi.longitude);
    var t = Date.parse(pos.fecha);
    if (!coordValida(lat, lng) || !t || !dsi.device) return null;
    return { serie: dsi.device.serialNumber, lat: lat, lng: lng, t: t, vel: numero(dsi.speed), rumbo: numero(dsi.bearing), fuente: pos.fuenteUltima || null };
  }

  function distancia(a, b) {
    var r = Math.PI / 180;
    var dLat = (b.lat - a.lat) * r;
    var dLng = (b.lng - a.lng) * r;
    var h = Math.pow(Math.sin(dLat / 2), 2) + Math.cos(a.lat * r) * Math.cos(b.lat * r) * Math.pow(Math.sin(dLng / 2), 2);
    return 12742000 * Math.asin(Math.min(1, Math.sqrt(h)));
  }

  /* Vale la pena leer Firestore: el GO no comunica o su último dato ya está atrasado */
  function esCandidato(go, cfg, ahora) {
    return go.comunica === false || !go.t || ahora - go.t > cfg.atrasoMin * 60000;
  }

  /* go = {lat, lng, t, comunica}. Devuelve null si alcanza con el ícono de MyGeotab,
     o {tapar, vieja}: hay que mostrar la posición WiFi. */
  function decidir(go, wifi, cfg, ahora) {
    if (!wifi || wifi.t > ahora + 5 * 60000) return null;           // reloj del equipo adelantado
    if (go.t && wifi.t - go.t <= cfg.atrasoMin * 60000) return null;
    var hayGo = coordValida(go.lat, go.lng);
    var lejos = !hayGo || distancia(go, wifi) > cfg.distanciaM;
    // Estacionado, el GO comunica cada tanto: si la posición es la misma no hay nada que corregir.
    if (go.comunica !== false && !lejos) return null;
    return { tapar: hayGo && lejos, vieja: ahora - wifi.t > cfg.viejaMin * 60000 };
  }

  /* Consulta de Firestore por serie del GO: solo devuelve (y cobra) los vehículos que tienen monitor. */
  function consulta(series) {
    return {
      structuredQuery: {
        from: [{ collectionId: 'vehiculos' }],
        select: { fields: [{ fieldPath: 'deviceStatusInfo' }, { fieldPath: 'posicion' }] },
        where: {
          fieldFilter: {
            field: { fieldPath: 'deviceStatusInfo.device.serialNumber' },
            op: 'IN',
            value: { arrayValue: { values: series.map(function (x) { return { stringValue: x }; }) } }
          }
        }
      }
    };
  }

  function hace(ms) {
    var m = Math.max(0, Math.round(ms / 60000));
    if (m < 1) return 'hace menos de 1 min';
    if (m < 60) return 'hace ' + m + ' min';
    if (m < 1440) return 'hace ' + Math.floor(m / 60) + ' h ' + (m % 60) + ' min';
    return 'hace ' + Math.floor(m / 1440) + ' d';
  }

  var L = { CFG_DEF: CFG_DEF, campos: campos, posicionDeDoc: posicionDeDoc, distancia: distancia, esCandidato: esCandidato, decidir: decidir, consulta: consulta, hace: hace };
  if (typeof module !== 'undefined' && module.exports) module.exports = L;
  else raiz.MapaWifiLogic = L;
})(this);
