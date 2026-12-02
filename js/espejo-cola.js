// espejo-cola.js — FASE 3 almacenamiento · copia espejo en IndexedDB de las colas críticas.
// IDÉNTICO en ME y WH (solo cambia la configuración que cada app le pasa).
//
// Objetivo: si el navegador borra o pierde localStorage (presión de memoria, "limpiar datos", cuota), las colas con
// dinero/trabajo sin enviar se recuperan de IndexedDB. localStorage SIGUE siendo la fuente de verdad del día a día:
// el espejo solo se escribe (asíncrono, fire-and-forget) y solo se lee UNA vez, al arrancar.
//
// Registro espejo (IDB, clave `espejo:<clave>`): { valor:string|null, ts, ver, h }
//   valor = el string EXACTO que se escribió en localStorage (null = la clave se quitó a propósito)
//   ts    = reloj de la escritura (monótono por clave) · ver = contador · h = huella del valor
// Meta en localStorage (`__espejo_meta`): { <clave>: { ts, h } } de la última escritura que PASÓ por el espejo y entró
// en localStorage. Sirve para saber si localStorage cambió "por fuera" (pestaña vieja sin espejo) → gana localStorage.
//
// Reglas de arranque (decidir):
//   huella(localStorage) == huella(espejo)                          → igual, nada que hacer
//   sin espejo                                                      → gana localStorage (se siembra el espejo)
//   localStorage vacío + espejo con valor
//        · meta dice "quitada a propósito" y es posterior al espejo → se queda vacío (espejo atrasado)
//        · si no                                                    → RESTAURAR desde el espejo
//   localStorage con valor distinto
//        · meta == localStorage Y el espejo es MÁS NUEVO que meta   → RESTAURAR (la escritura a localStorage falló por cuota)
//        · si no (meta distinta/ausente = pestaña vieja, o espejo atrasado) → gana localStorage
// Nunca se mezclan contenidos: gana UNO entero. Si IDB no existe o falla, no se hace nada (todo como antes).
(function (root) {
  'use strict';

  var PFX = 'espejo:';
  var META = '__espejo_meta';

  // Huella barata y estable: longitud + FNV-1a 32 bits. null → 'null'.
  function huella(s) {
    if (s === null || s === undefined) return 'null';
    s = String(s);
    var h = 0x811c9dc5;
    for (var i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619) >>> 0; }
    return s.length + ':' + h.toString(36);
  }

  // Decisión pura (testeable). cur: string|null · esp: registro|null · meta: {ts,h}|null
  function decidir(cur, esp, meta) {
    var hc = huella(cur);
    if (!esp || typeof esp !== 'object' || !('valor' in esp)) return cur === null ? 'nada' : 'ls';
    var hm = esp.h || huella(esp.valor);
    if (hc === hm) return 'igual';
    var tsEsp = Number(esp.ts) || 0;
    if (cur === null) {
      // localStorage sin la clave y el espejo con valor (esp.valor !== null porque hc != hm)
      if (meta && meta.h === 'null' && (Number(meta.ts) || 0) >= tsEsp) return 'ls';   // quitada a propósito: el espejo quedó atrasado
      return 'espejo';
    }
    if (meta && meta.h === hc && tsEsp > (Number(meta.ts) || 0)) return 'espejo';        // escritura que no entró por cuota
    return 'ls';
  }

  // opts: { claves:[...], idb:{get(k),put(k,v)}, ls?, ahora?, log?, escribir?(k,raw)→bool, quitar?(k), alRestaurar?(lista), timeoutMs? }
  function crear(opts) {
    opts = opts || {};
    var claves = new Set(opts.claves || []);
    var idb = opts.idb;
    var ahora = opts.ahora || function () { return Date.now(); };
    var log = opts.log || function () {};
    var timeoutMs = opts.timeoutMs || 3000;
    function LS() { try { return opts.ls || root.localStorage || null; } catch (_) { return null; } }

    var ver = new Map();        // clave → contador local
    var lastTs = new Map();     // clave → último ts emitido (monótono)
    var pend = new Map();       // clave → último registro por volcar a IDB
    var cadena = Promise.resolve();
    var enMemoria = new Map();  // clave → valor restaurado cuando ni así entró en localStorage (cuota)
    var inicio = false;

    function leerMeta() {
      try { var ls = LS(); var r = ls && ls.getItem(META); var m = r ? JSON.parse(r) : null; return (m && typeof m === 'object') ? m : {}; }
      catch (_) { return {}; }
    }
    function escribirMeta(m) { try { var ls = LS(); if (ls) ls.setItem(META, JSON.stringify(m)); } catch (_) {} }
    function nuevoTs(k) { var t = Math.max(ahora(), (lastTs.get(k) || 0) + 1); lastTs.set(k, t); return t; }

    function volcar() {
      cadena = cadena.then(function () {
        if (!pend.size) return;
        var items = Array.from(pend.entries()); pend.clear();
        return items.reduce(function (p, kv) {
          return p.then(function () { return idb.put(PFX + kv[0], kv[1]); }).catch(function (e) { log('[espejo] put falló ' + kv[0], e && (e.name || e.message)); });
        }, Promise.resolve());
      }).catch(function () {});
      return cadena;
    }

    // UNICO punto de paso de cada escritura/borrado de una clave espejada. valor=null → quitada.
    // okLS=false → la escritura en localStorage NO entró (el valor vive solo en memoria): igual se espeja, con ts
    // más nuevo que el meta, y así el próximo arranque lo restaura. Nunca lanza.
    function registrar(k, valor, okLS) {
      try {
        if (!claves.has(k) || !idb) return;
        if (valor !== null && valor !== undefined && typeof valor !== 'string') valor = String(valor);
        if (valor === undefined) valor = null;
        var v = (ver.get(k) || 0) + 1; ver.set(k, v);
        var rec = { valor: valor, ts: nuevoTs(k), ver: v, h: huella(valor) };
        if (okLS !== false) { var m = leerMeta(); m[k] = { ts: rec.ts, h: rec.h }; escribirMeta(m); enMemoria.delete(k); }
        pend.set(k, rec);
        Promise.resolve().then(volcar);
      } catch (_) {}
    }

    function conTimeout(p) {
      return new Promise(function (res) {
        var t = setTimeout(function () { res({ timeout: true }); }, timeoutMs);
        p.then(function (v) { clearTimeout(t); res({ v: v }); }, function (e) { clearTimeout(t); res({ error: e }); });
      });
    }

    // Arranque: compara espejo vs localStorage por clave y restaura donde corresponde. Nunca rechaza.
    // Resuelve { restauradas:[{clave,items,bytes,fallo}], sembradas:n, estado:'ok'|'timeout'|'error'|'sin-idb' }.
    function hidratar() {
      var salida = { restauradas: [], sembradas: 0, estado: 'ok' };
      if (!idb || !LS()) { salida.estado = 'sin-idb'; return Promise.resolve(salida); }
      var cancelado = false;
      var trabajo = (async function () {
        var meta0 = leerMeta();
        var lista = Array.from(claves);
        var v0 = {}; lista.forEach(function (k) { v0[k] = ver.get(k) || 0; });
        var espejos = {};
        for (var i = 0; i < lista.length; i++) { var kk = lista[i]; espejos[kk] = await idb.get(PFX + kk); if (cancelado) return; }
        var ls = LS();
        var restauradas = [];
        for (var j = 0; j < lista.length; j++) {
          var k = lista[j];
          if ((ver.get(k) || 0) !== v0[k]) continue;                 // alguien escribió mientras tanto: esa escritura ya se espejó, gana
          var cur = null; try { cur = ls.getItem(k); } catch (_) {}
          var esp = espejos[k] || null;
          var meta = (meta0 && meta0[k]) || null;
          var d = decidir(cur, esp, meta);
          if (d === 'espejo') {
            var valor = esp.valor;
            var ok = true;
            try {
              if (valor === null) { if (opts.quitar) opts.quitar(k); else ls.removeItem(k); }
              else if (opts.escribir) ok = opts.escribir(k, valor) !== false;
              else ls.setItem(k, valor);
            } catch (_) { ok = false; }
            var contenido = null;
            try { contenido = ls.getItem(k); } catch (_) {}
            if (valor !== null && contenido !== valor) { ok = false; enMemoria.set(k, valor); }   // ni así entró: se sirve de memoria
            var items = -1; try { var p = JSON.parse(valor); if (Array.isArray(p)) items = p.length; else if (p && Array.isArray(p.data)) items = p.data.length; } catch (_) {}
            restauradas.push({ clave: k, items: items, bytes: valor ? valor.length : 0, fallo: !ok, quitada: valor === null, desde: cur === null ? 'vacio' : 'cuota' });
            if (ok) { var m1 = leerMeta(); m1[k] = { ts: Number(esp.ts) || ahora(), h: esp.h || huella(valor) }; escribirMeta(m1); }
            ver.set(k, (ver.get(k) || 0) + 1);
          } else if (d === 'ls') {
            // localStorage manda (pestaña vieja o espejo atrasado): se sincroniza el espejo y el meta con lo real
            var rec = { valor: cur, ts: nuevoTs(k), ver: (ver.get(k) || 0) + 1, h: huella(cur) };
            ver.set(k, rec.ver);
            var m2 = leerMeta(); m2[k] = { ts: rec.ts, h: rec.h }; escribirMeta(m2);
            pend.set(k, rec);
            salida.sembradas++;
          } else if (d === 'igual') {
            if (!meta || meta.h !== huella(cur)) { var m3 = leerMeta(); m3[k] = { ts: Number(esp.ts) || ahora(), h: huella(cur) }; escribirMeta(m3); }
          }
        }
        await volcar();
        return restauradas;
      })();
      return conTimeout(trabajo).then(function (r) {
        inicio = true;
        if (r.timeout) { cancelado = true; salida.estado = 'timeout'; log('[espejo] IDB tardó demasiado: se sigue con localStorage'); return salida; }
        if (r.error) { salida.estado = 'error'; log('[espejo] IDB falló: se sigue con localStorage', r.error && (r.error.name || r.error.message)); return salida; }
        salida.restauradas = r.v || [];
        if (salida.restauradas.length) {
          salida.restauradas.forEach(function (x) { log('[espejo] RESTAURADA ' + x.clave + ' (' + x.desde + ') items=' + x.items + (x.fallo ? ' · SOLO EN MEMORIA' : '')); });
          try { if (opts.alRestaurar) opts.alRestaurar(salida.restauradas); } catch (_) {}
        }
        return salida;
      }).catch(function () { salida.estado = 'error'; return salida; });
    }

    return {
      claves: claves, registrar: registrar, hidratar: hidratar, decidir: decidir,
      memoria: function (k) { return enMemoria.has(k) ? enMemoria.get(k) : null; },
      esperar: function () { return volcar(); },
      esClave: function (k) { return claves.has(k); },
      iniciado: function () { return inicio; }
    };
  }

  var api = { crear: crear, decidir: decidir, huella: huella, PFX: PFX, META: META };
  root.EspejoCola = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : (typeof globalThis !== 'undefined' ? globalThis : this));
