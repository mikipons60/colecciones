/* app.js - Colecciones (solo lectura) desde OneDrive. */
(function () {
  'use strict';
  var CFG = window.GM_CONFIG, Core = window.GMCore;
  var G = 'https://graph.microsoft.com/v1.0';
  var SCOPES = 'Files.Read offline_access';
  var AUTH = (CFG.authority || 'https://login.microsoftonline.com/consumers').replace(/\/$/, '');
  var REDIRECT = (location.origin + location.pathname).replace(/index\.html$/, '');

  // ------------------------------------------------------------------ utilidades
  function $(s, r) { return (r || document).querySelector(s); }
  function el(tag, props, kids) {
    var e = document.createElement(tag);
    if (props) Object.keys(props).forEach(function (k) {
      if (k === 'class') e.className = props[k];
      else if (k === 'text') e.textContent = props[k];
      else if (k === 'style') e.setAttribute('style', props[k]);
      else if (k.indexOf('on') === 0) e.addEventListener(k.substring(2), props[k]);
      else if (props[k] !== null && props[k] !== undefined) e.setAttribute(k, props[k]);
    });
    (kids || []).forEach(function (c) { if (c) e.appendChild(typeof c === 'string' ? document.createTextNode(c) : c); });
    return e;
  }
  function ls(k, v) { try { if (v === undefined) return localStorage.getItem(k); if (v === null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) { } return null; }
  function b64url(buf) { var s = ''; new Uint8Array(buf).forEach(function (b) { s += String.fromCharCode(b); }); return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  function rnd(n) { var a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }
  function encPath(p) { return String(p).split('/').filter(Boolean).map(encodeURIComponent).join('/'); }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  // ------------------------------------------------------------------ textos
  var TR = {
    es: {
      app: 'Colecciones', login: 'Entrar con Microsoft', loginHelp: 'Se pedirá permiso de solo lectura sobre tu OneDrive. Los datos van directamente de tu OneDrive a este móvil.',
      search: 'Buscar…', filters: 'Filtros', clear: 'Limpiar filtros', show: 'Ver {n} resultados', results: '{n} de {m}',
      sort: 'Ordenar', sortExcel: 'Orden del Excel', sortAZ: 'A–Z', sortZA: 'Z–A', sortNew: 'Últimos añadidos primero',
      dupOnly: 'Solo duplicados', refresh: 'Actualizar', updated: 'Actualizado', offline: 'Sin conexión: se muestran los últimos datos guardados',
      various: 'Varios', discs: '{n} de {m} discos · {s} canciones', tracks: 'canciones', cdn: 'Disco {n}', noCover: 'Sin carátula',
      loading: 'Cargando…', theme: 'Tema', themeAuto: 'Automático', themeLight: 'Claro', themeDark: 'Oscuro', lang: 'Idioma', logout: 'Cerrar sesión',
      close: 'Cerrar', openLink: 'Abrir enlace', openFA: 'Abrir en Filmaffinity', noPoster: 'Sin cartel', dup: 'duplicado', empty: 'No hay resultados',
      sd: '(sin dato)', st: '(sin etiquetas)', errFile: 'No se pudo cargar el Excel', errIndex: 'No encuentro el archivo de colecciones en tu OneDrive: ', errNotFound: 'No encuentro este archivo en tu OneDrive: ', menu: 'Menú',
      collection: 'Colección', prev: 'Anterior', next: 'Siguiente', notConfigured: 'Falta configurar el identificador de aplicación en config.js.', signedOut: 'Sesión cerrada.',
      expired: 'La sesión ha caducado. Toca aquí para entrar de nuevo (mientras tanto se ven los últimos datos guardados).', badState: 'El inicio de sesión no es válido. Vuelve a pulsar «Entrar con Microsoft».'
    },
    ca: {
      app: 'Col·leccions', login: 'Entrar amb Microsoft', loginHelp: "Es demanarà permís de només lectura sobre el teu OneDrive. Les dades van directament del teu OneDrive a aquest mòbil.",
      search: 'Cerca…', filters: 'Filtres', clear: 'Neteja filtres', show: 'Veure {n} resultats', results: '{n} de {m}',
      sort: 'Ordena', sortExcel: "Ordre de l'Excel", sortAZ: 'A–Z', sortZA: 'Z–A', sortNew: 'Últims afegits primer',
      dupOnly: 'Només duplicats', refresh: 'Actualitza', updated: 'Actualitzat', offline: 'Sense connexió: es mostren les últimes dades desades',
      various: 'Varis', discs: '{n} de {m} discos · {s} cançons', tracks: 'cançons', cdn: 'Disc {n}', noCover: 'Sense caràtula',
      loading: 'Carregant…', theme: 'Tema', themeAuto: 'Automàtic', themeLight: 'Clar', themeDark: 'Fosc', lang: 'Idioma', logout: 'Tanca la sessió',
      close: 'Tanca', openLink: 'Obre l\'enllaç', openFA: 'Obre a Filmaffinity', noPoster: 'Sense cartell', dup: 'duplicat', empty: 'No hi ha resultats',
      sd: '(sense dada)', st: '(sense etiquetes)', errFile: "No s'ha pogut carregar l'Excel", errIndex: "No trobo l'arxiu de col·leccions al teu OneDrive: ", errNotFound: "No trobo aquest arxiu al teu OneDrive: ", menu: 'Menú',
      collection: 'Col·lecció', prev: 'Anterior', next: 'Següent', notConfigured: "Falta configurar l'identificador d'aplicació a config.js.", signedOut: 'Sessió tancada.',
      expired: 'La sessió ha caducat. Toca aquí per entrar de nou (mentrestant es veuen les últimes dades desades).', badState: "L'inici de sessió no és vàlid. Torna a prémer «Entrar amb Microsoft»."
    }
  };
  var langExplicit = ls('gm.lang') || null;
  var lang = langExplicit;
  function t(k, vars) {
    var s = (TR[lang] || TR.es)[k] || k;
    if (vars) Object.keys(vars).forEach(function (v) { s = s.replace('{' + v + '}', vars[v]); });
    return s;
  }
  function tr2(o) { if (!o) return ''; if (typeof o === 'string') return o; return o[lang] || o.es || o.ca || ''; }
  function keyLabel(k) { return k === Core.SD ? t('sd') : (k === Core.ST ? t('st') : k); }

  // ------------------------------------------------------------------ tema
  var theme = ls('gm.theme') || 'auto';
  function applyTheme() {
    var dark = theme === 'dark' || (theme === 'auto' && window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches);
    document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
    var m = $('meta[name=theme-color]'); if (m) m.setAttribute('content', dark ? '#341E64' : '#512DA8');
  }
  if (window.matchMedia) matchMedia('(prefers-color-scheme: dark)').addEventListener('change', applyTheme);

  // ------------------------------------------------------------------ IndexedDB (cache en el movil)
  var dbp = null;
  function db() {
    if (!dbp) dbp = new Promise(function (res, rej) {
      var rq = indexedDB.open('gm-cache', 1);
      rq.onupgradeneeded = function () { rq.result.createObjectStore('kv'); };
      rq.onsuccess = function () { res(rq.result); };
      rq.onerror = function () { rej(rq.error); };
    });
    return dbp;
  }
  async function kvGet(k) { try { var d = await db(); return await new Promise(function (res) { var r = d.transaction('kv').objectStore('kv').get(k); r.onsuccess = function () { res(r.result); }; r.onerror = function () { res(undefined); }; }); } catch (e) { return undefined; } }
  async function kvSet(k, v) { try { var d = await db(); await new Promise(function (res) { var tx = d.transaction('kv', 'readwrite'); tx.objectStore('kv').put(v, k); tx.oncomplete = res; tx.onerror = res; }); } catch (e) { } }
  async function kvClear() { try { var d = await db(); await new Promise(function (res) { var tx = d.transaction('kv', 'readwrite'); tx.objectStore('kv').clear(); tx.oncomplete = res; tx.onerror = res; }); } catch (e) { } }

  // ------------------------------------------------------------------ autenticacion (OAuth2 + PKCE, sin librerias)
  var tok = null;
  try { tok = JSON.parse(ls('gm.tok') || 'null'); } catch (e) { tok = null; }
  function saveTok() { ls('gm.tok', tok ? JSON.stringify(tok) : null); }
  async function login() {
    var verifier = rnd(48), state = rnd(16);
    var ch = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
    ls('gm.pkce', JSON.stringify({ v: verifier, s: state }));
    var p = new URLSearchParams({
      client_id: CFG.clientId, response_type: 'code', redirect_uri: REDIRECT, response_mode: 'query',
      scope: SCOPES, code_challenge: ch, code_challenge_method: 'S256', state: state, prompt: 'select_account'
    });
    location.href = AUTH + '/oauth2/v2.0/authorize?' + p.toString();
  }
  async function tokenRequest(params) {
    var r = await fetch(AUTH + '/oauth2/v2.0/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(params).toString() });
    var j = await r.json();
    if (!r.ok) { var e = new Error(j.error_description || j.error || 'token'); e.code = j.error; throw e; }
    tok = { access: j.access_token, exp: Date.now() + (j.expires_in || 3600) * 1000, refresh: j.refresh_token || (tok && tok.refresh) };
    saveTok();
    return tok;
  }
  async function handleRedirect() {
    var q = new URLSearchParams(location.search);
    if (q.get('error')) { var msg = q.get('error_description') || q.get('error'); history.replaceState(null, '', REDIRECT); throw new Error(msg); }
    var code = q.get('code');
    if (!code) return;
    var saved = null; try { saved = JSON.parse(ls('gm.pkce') || 'null'); } catch (e) { }
    history.replaceState(null, '', REDIRECT);
    if (!saved || saved.s !== q.get('state')) throw new Error(t('badState'));
    ls('gm.pkce', null);
    await tokenRequest({ client_id: CFG.clientId, grant_type: 'authorization_code', code: code, redirect_uri: REDIRECT, code_verifier: saved.v, scope: SCOPES });
  }
  async function getToken(force) {
    if (tok && !force && tok.exp - 60000 > Date.now()) return tok.access;
    if (tok && tok.refresh) {
      try { await tokenRequest({ client_id: CFG.clientId, grant_type: 'refresh_token', refresh_token: tok.refresh, scope: SCOPES }); return tok.access; }
      catch (e) { if (e.code === 'invalid_grant' || e.code === 'interaction_required') { tok = null; saveTok(); } else throw e; }
    }
    var err = new Error('login'); err.code = 'NEEDLOGIN'; throw err;
  }
  function logout() { tok = null; saveTok(); kvClear(); ls('gm.pkce', null); location.reload(); }

  // ------------------------------------------------------------------ Graph (solo lectura)
  async function gfetch(url, opt) {
    for (var i = 0; i < 2; i++) {
      var token = await getToken(i === 1);
      var o = Object.assign({}, opt || {}); o.headers = Object.assign({ Authorization: 'Bearer ' + token }, o.headers || {});
      var r = await fetch(url, o);
      if (r.status === 401 && i === 0) continue;
      return r;
    }
  }
  async function getMeta(path) {
    var r = await gfetch(G + '/me/drive/root:/' + encPath(path) + '?select=id,name,eTag,cTag,lastModifiedDateTime,@microsoft.graph.downloadUrl');
    if (r.status === 404) return null;
    if (!r.ok) throw new Error('OneDrive ' + r.status);
    return r.json();
  }
  async function download(path, meta) {
    var m = meta || await getMeta(path);
    if (!m) return null;
    var u = m['@microsoft.graph.downloadUrl'], r = null;
    if (u) { try { r = await fetch(u); } catch (e) { r = null; } }
    if (!r || !r.ok) r = await gfetch(G + '/me/drive/root:/' + encPath(path) + ':/content');
    if (!r.ok) throw new Error('OneDrive ' + r.status);
    return { buf: await r.arrayBuffer(), meta: m };
  }
  async function listThumbs(folder) {
    var map = {}, url = G + '/me/drive/root:/' + encPath(folder) + ':/children?$top=200&$select=name,id&$expand=thumbnails($select=medium,large)';
    while (url) {
      var r = await gfetch(url);
      if (!r.ok) break;
      var j = await r.json();
      (j.value || []).forEach(function (it) {
        var th = it.thumbnails && it.thumbnails[0];
        if (th) map[it.name.toLowerCase()] = { m: th.medium && th.medium.url, l: (th.large && th.large.url) || (th.medium && th.medium.url) };
      });
      url = j['@odata.nextLink'] || null;
    }
    return map;
  }

  // ------------------------------------------------------------------ estado
  var S = {
    colId: ls('gm.col') || '', col: null, wb: null, cfg: null, ini: null, models: {}, colors: {}, thumbs: {},
    sheet: null, q: '', sel: {}, dup: false, sort: 'excel', rows: [], logos: {}, updated: null, offline: false
  };
  function curCol() { return CFG.colecciones.filter(function (c) { return c.id === S.colId; })[0] || CFG.colecciones[0]; }
  async function loadIndex() {
    var path = CFG.indice || 'Colecciones/colecciones.json', cached = await kvGet('index'), txt = null;
    try {
      var d = await download(path);
      if (d) { txt = new TextDecoder().decode(d.buf); await kvSet('index', txt); }
    } catch (e) { if (e.code === 'NEEDLOGIN') { if (!cached) throw e; } }
    if (!txt) txt = cached;
    if (!txt) throw new Error(t('errIndex') + path);
    var j = Core.parseCfg(txt);
    if (!j || !j.colecciones || !j.colecciones.length) throw new Error(t('errIndex') + path);
    CFG.colecciones = j.colecciones;
    if (!CFG.colecciones.some(function (c) { return c.id === S.colId; })) S.colId = CFG.colecciones[0].id;
  }
  function sheetsList() {
    var out = [];
    var cs = S.cfg && S.cfg.hojas ? S.cfg.hojas : null;
    if (cs) cs.forEach(function (h) {
      var s = S.wb.sheets.filter(function (x) { return x.name.toLowerCase() === String(h.hoja).toLowerCase(); })[0];
      if (s) out.push({ name: s.name, cfg: h, title: h.titulo || s.name, logo: h.logo });
    });
    if (!out.length) S.wb.sheets.forEach(function (s) {
      if (s.hidden) return;
      if (S.cfg && S.cfg.hojaListas && s.name.toLowerCase() === String(S.cfg.hojaListas).toLowerCase()) return;
      out.push({ name: s.name, cfg: null, title: s.name, logo: null });
    });
    return out;
  }
  function listRows() {
    var n = S.cfg && S.cfg.hojaListas;
    var s = S.wb.sheets.filter(function (x) { return n ? x.name.toLowerCase() === String(n).toLowerCase() : x.name.toLowerCase() === 'taules'; })[0];
    return s ? s.rows : null;
  }
  function model() {
    var sh = S.sheet;
    if (!S.models[sh.name]) {
      var sheet = S.wb.sheets.filter(function (x) { return x.name === sh.name; })[0];
      var m = Core.buildSheetModel(sheet, sh.cfg, listRows());
      S.models[sh.name] = m;
      S.colors[sh.name] = Core.buildColorMaps(m, S.ini && S.ini.colores, S.col.excel);
    }
    return S.models[sh.name];
  }
  function imgFolder() {
    var im = S.col.imagenes;
    if (!im) return '';
    if (typeof im === 'string') return im;
    return im[S.sheet.name] || im['*'] || '';
  }

  // ------------------------------------------------------------------ carga
  function setBusy(msg) { var b = $('#banner'); if (msg) { b.textContent = msg; b.className = 'banner show'; } else b.className = 'banner'; }
  function showExpired() { var b = $('#banner'); b.textContent = t('expired'); b.className = 'banner show err'; b.onclick = function () { login(); }; }
  function showError(msg) { var b = $('#banner'); b.textContent = msg; b.className = 'banner show err'; }

  async function loadCollection(force) {
    S.col = curCol();
    var base = S.col.carpeta, ex = base + '/' + S.col.excel;
    var cfgName = S.col.config || S.col.excel.replace(/\.xlsx$/i, '') + '.gestor.json';
    var iniName = S.col.ini || 'GestorExcel.ini.json';
    var ckey = 'data:' + S.col.id;
    var cached = await kvGet(ckey);
    var haveCache = !!(cached && cached.buf);
    if (haveCache && !force) await applyData(cached, true);
    try {
      var meta = await getMeta(ex);
      if (!meta) { if (!haveCache) throw new Error(t('errNotFound') + ex); return; }
      S.offline = false;
      if (haveCache && cached.etag === meta.eTag && !force) { S.updated = cached.fetched; renderStatus(); return; }
      setBusy(t('loading'));
      var d = await download(ex, meta);
      var cj = null, ij = null;
      try { var cr = await download(base + '/' + cfgName); if (cr) cj = new TextDecoder().decode(cr.buf); } catch (e) { }
      try { var ir = await download(base + '/' + iniName); if (ir) ij = new TextDecoder().decode(ir.buf); } catch (e) { }
      var data = { buf: d.buf, etag: meta.eTag, cfg: cj, ini: ij, fetched: Date.now() };
      await kvSet(ckey, data);
      await applyData(data, false);
      setBusy(null);
    } catch (e) {
      if (e.code === 'NEEDLOGIN' && haveCache) { S.needLogin = true; setBusy(null); showExpired(); return; }
      if (e.code === 'NEEDLOGIN') throw e;
      if (haveCache) { S.offline = true; setBusy(null); renderStatus(); }
      else throw e;
    }
  }
  async function applyData(data, fromCache) {
    S.wb = await Core.readWorkbook(data.buf);
    S.cfg = Core.parseCfg(data.cfg);
    try { S.ini = data.ini ? JSON.parse(data.ini.replace(/^﻿/, '')) : null; } catch (e) { S.ini = null; }
    S.models = {}; S.colors = {}; S.updated = data.fetched;
    if (!langExplicit && S.ini && (S.ini.idioma === 'ca' || S.ini.idioma === 'es')) lang = S.ini.idioma;
    var list = sheetsList();
    var want = ls('gm.sheet.' + S.col.id) || (S.sheet && S.sheet.name);
    S.sheet = list.filter(function (s) { return s.name === want; })[0] || list[0];
    if (!fromCache || true) { /* mantener filtros si la hoja es la misma */ }
    S.thumbs = {};
    render();
    loadThumbs();
    loadLogo();
  }
  async function loadThumbs() {
    var f = imgFolder();
    if (!f || S.thumbs[f] !== undefined) return;
    S.thumbs[f] = {};
    var ck = 'thumbs:' + f, c = await kvGet(ck), fresh = false;
    if (c && c.map) { S.thumbs[f] = c.map; fresh = !S.forceThumbs && (Date.now() - c.t) < 40 * 60000; render(true); }
    if (fresh) return;
    try { var map = await listThumbs(f); S.forceThumbs = false; S.thumbs[f] = map; kvSet(ck, { t: Date.now(), map: map }); if (!c) render(true); else updateImgs(); } catch (e) { }
  }
  async function loadLogo() {
    var sh = S.sheet;
    if (!sh || !sh.logo) return;
    var key = S.col.id + '|' + sh.logo;
    if (S.logos[key]) { renderTop(); return; }
    var ck = 'logo:' + key, c = await kvGet(ck);
    if (c) { S.logos[key] = URL.createObjectURL(new Blob([c])); renderTop(); return; }
    try {
      var d = await download(S.col.carpeta + '/' + sh.logo);
      if (d) { await kvSet(ck, d.buf); S.logos[key] = URL.createObjectURL(new Blob([d.buf])); renderTop(); }
    } catch (e) { }
  }

  // ------------------------------------------------------------------ interfaz
  function chip(text, color, extra) {
    var c = el('span', { class: 'chip' + (extra ? ' ' + extra : ''), text: text });
    if (color) { c.style.background = color; c.style.color = Core.contrastFg(color); c.style.borderColor = 'transparent'; }
    return c;
  }
  function thumbUrl(v, big) {
    var f = imgFolder(); if (!f || !v) return null;
    var name = v.split(/[\\/]/).pop().toLowerCase();
    var th = (S.thumbs[f] || {})[name];
    return th ? (big ? th.l : th.m) : null;
  }
  function posterUrl(m, row, big) {
    if (!m.imgCol) return null;
    return thumbUrl(row.t[m.cols.indexOf(m.imgCol)] || '', big);
  }
  function discMode() { return !!(S.sheet && S.sheet.cfg && S.sheet.cfg.discos); }
  function total() { return discMode() ? (S.discs || []).length : S.rows.length; }

  function renderTop() {
    var sh = S.sheet, key = S.col.id + '|' + (sh && sh.logo);
    var logo = $('#logo');
    if (S.logos[key]) { logo.src = S.logos[key]; logo.style.visibility = 'visible'; } else logo.style.visibility = 'hidden';
    $('#title').textContent = sh ? tr2(sh.title) : t('app');
    var cs = $('#colsel');
    cs.innerHTML = '';
    if (CFG.colecciones.length > 1) {
      CFG.colecciones.forEach(function (c) { cs.appendChild(el('option', { value: c.id, text: tr2(c.nombre) })); });
      cs.value = S.colId; cs.style.display = '';
    } else cs.style.display = 'none';
    var tabs = $('#tabs'); tabs.innerHTML = '';
    if (S.wb) sheetsList().forEach(function (s) {
      tabs.appendChild(el('button', {
        class: 'tab' + (s.name === sh.name ? ' on' : ''), text: tr2(s.title), onclick: function () {
          if (s.name === S.sheet.name) return;
          S.sheet = s; ls('gm.sheet.' + S.col.id, s.name); S.q = ''; S.sel = {}; S.dup = false; $('#q').value = '';
          render(); loadThumbs(); loadLogo();
        }
      }));
    });
    $('#q').placeholder = t('search');
    document.documentElement.lang = lang;
  }
  function renderStatus() {
    var m = S.sheet && S.wb ? model() : null;
    var parts = [];
    if (m && discMode()) parts.push(t('discs', { n: (S.discs || []).length, m: S.discAll || 0, s: S.rows.length }));
    else if (m) parts.push(t('results', { n: S.rows.length, m: m.rows.length }));
    if (S.updated) parts.push(t('updated') + ' ' + new Date(S.updated).toLocaleString(lang === 'ca' ? 'ca-ES' : 'es-ES', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }));
    $('#status').textContent = parts.join(' · ');
    if (S.offline) showError(t('offline')); else if (!$('#banner').classList.contains('show') || !$('#banner').classList.contains('err')) { }
    var n = 0; Object.keys(S.sel).forEach(function (k) { n += S.sel[k].size ? 1 : 0; }); if (S.dup) n++;
    var b = $('#fbadge'); b.textContent = n; b.style.display = n ? '' : 'none';
  }

  var renderTok = 0;
  function updateImgs() { render(true); }
  function render(keepScroll) {
    if (!S.wb || !S.sheet) return;
    var m = model(), colors = S.colors[S.sheet.name] || {};
    renderTop();
    S.rows = Core.sortRows(m, Core.filterRows(m, S), S.sort);
    var dm = discMode();
    if (dm) {
      var dc = Core.discCfg(S.sheet.cfg);
      S.discs = Core.buildDiscs(m, S.rows, dc, S.sort);
      S.discAll = Core.buildDiscs(m, m.rows, dc, 'excel').length;
    }
    renderStatus();
    var list = $('#list'), y = list.scrollTop;
    list.innerHTML = '';
    if (!S.rows.length) { list.appendChild(el('div', { class: 'empty', text: t('empty') })); return; }
    var frag = document.createDocumentFragment();
    var items = dm ? S.discs : S.rows, tok = ++renderTok, FIRST = 40, CH = 120;
    var mk = function (i) { return dm ? discCard(items[i], i) : card(m, items[i], i, colors); };
    for (var i0 = 0; i0 < Math.min(FIRST, items.length); i0++) frag.appendChild(mk(i0));
    list.appendChild(frag);
    if (keepScroll) list.scrollTop = y;
    var next = FIRST;
    (function more() {
      if (tok !== renderTok || next >= items.length) return;
      var f2 = document.createDocumentFragment(), end = Math.min(next + CH, items.length);
      for (; next < end; next++) f2.appendChild(mk(next));
      list.appendChild(f2);
      setTimeout(more, 0);
    })();
  }
  function card(m, row, i, colors) {
    var ti = m.cols.indexOf(m.titleCol);
    var chips = el('div', { class: 'chips' }), meta = [], tags = null;
    m.cols.forEach(function (col, ci) {
      var v = row.t[ci];
      if (!v || col === m.titleCol || col.rol === 'id' || col.rol === 'imagen' || col.rol === 'enlace' || col.rol === 'texto' || col.grid === false) return;
      if (col.colores && colors[col.nombre]) {
        var c = colors[col.nombre][v];
        chips.appendChild(chip(col.rol === 'numero' ? col.nombre + ' ' + v : v, c));
      } else if (col.rol === 'etiquetas') {
        tags = el('div', { class: 'tags' }); Core.splitTags(v).slice(0, 4).forEach(function (g) { tags.appendChild(el('span', { class: 'tag', text: g })); });
      } else if (col.rol === 'lista' || col.rol === 'mesany' || col.rol === 'fecha' || col.rol === 'numero' || col.rol === 'corto') {
        meta.push(Core.displayValue(m, row, col));
      }
    });
    var th = null;
    if (m.imgCol) {
      var url = posterUrl(m, row, false);
      th = el('div', { class: 'thumb' });
      if (url) th.appendChild(el('img', { src: url, loading: 'lazy', alt: '' }));
    }
    var body = el('div', { class: 'cbody' }, [
      el('div', { class: 'ctitle' }, [row.t[ti] || '—', row.dup ? el('span', { class: 'dupb', text: t('dup') }) : null]),
      chips.childNodes.length ? chips : null,
      meta.length ? el('div', { class: 'cmeta', text: meta.join(' · ') }) : null,
      tags
    ]);
    return el('div', { class: 'card', onclick: function () { openDetail(i); } }, th ? [th, body] : [body]);
  }

  function discMeta(d) {
    var parts = [];
    if (d.ano) parts.push(d.ano);
    if (d.generos.length) parts.push(d.generos.slice(0, 2).join(', '));
    parts.push(d.songs.length + ' ' + t('tracks'));
    return parts.join(' · ');
  }
  function discArtist(d) { return d.multi ? t('various') : (d.artista || '—'); }
  function discCard(d, i) {
    var th = el('div', { class: 'thumb sq' });
    var url = thumbUrl(d.cover, false);
    if (url) th.appendChild(el('img', { src: url, loading: 'lazy', alt: '' }));
    var body = el('div', { class: 'cbody' }, [
      el('div', { class: 'ctitle', text: d.disco || '—' }),
      el('div', { class: 'cartist', text: discArtist(d) }),
      el('div', { class: 'cmeta', text: discMeta(d) })
    ]);
    return el('div', { class: 'card', onclick: function () { openDetail(i); } }, [th, body]);
  }
  function stars(n) { n = parseInt(n, 10) || 0; return n > 0 ? '★★★★★'.substring(0, Math.min(n, 5)) : ''; }
  function fillDisc(box, d, m) {
    var dc = Core.discCfg(S.sheet.cfg);
    var ic = Core.colIdx(m, dc.cd), ip = Core.colIdx(m, dc.pista), idu = Core.colIdx(m, dc.duracion), iv = Core.colIdx(m, dc.valoracion);
    var ti = m.cols.indexOf(m.titleCol), ie = m.etqCol ? m.cols.indexOf(m.etqCol) : -1;
    var big = thumbUrl(d.cover, true);
    var ph = el('div', { class: 'poster sq' });
    if (big) ph.appendChild(el('img', { src: big, alt: '' })); else ph.appendChild(el('div', { class: 'noposter sqn', text: t('noCover') }));
    box.appendChild(ph);
    box.appendChild(el('h2', { class: 'dtitle', text: d.disco || '—' }));
    box.appendChild(el('div', { class: 'dartist', text: discArtist(d) }));
    box.appendChild(el('div', { class: 'cmeta dmeta', text: discMeta(d) }));
    var cds = {}; d.songs.forEach(function (r) { cds[Core.colIdx(m, dc.cd) >= 0 ? (r.t[ic] || '1') : '1'] = 1; });
    var multi = Object.keys(cds).length > 1, lastCd = null;
    var wrap = el('div', { class: 'songs' });
    var filtering = d.hit.size < d.songs.length;
    d.songs.forEach(function (r) {
      var cd = ic >= 0 ? (r.t[ic] || '1') : '1';
      if (multi && cd !== lastCd) { wrap.appendChild(el('div', { class: 'lbl', text: t('cdn', { n: cd }) })); lastCd = cd; }
      var star = iv >= 0 ? stars(r.t[iv]) : '';
      var tg = ie >= 0 ? r.t[ie] : '';
      var main = el('div', { class: 'smain' }, [
        el('div', { class: 'stitle', text: r.t[ti] || '—' }),
        (star || tg || d.multi) ? el('div', { class: 'ssub' }, [d.multi ? el('span', { text: (r.t[Core.colIdx(m, dc.artista)] || '') + (star || tg ? '  ' : '') }) : null, star ? el('span', { class: 'star', text: star }) : null, tg ? el('span', { text: (star ? '  ' : '') + Core.splitTags(tg).join(', ') }) : null]) : null
      ]);
      wrap.appendChild(el('div', { class: 'song' + (filtering && d.hit.has(r) ? ' hit' : '') }, [
        el('div', { class: 'snum', text: ip >= 0 ? (r.t[ip] || '') : '' }), main, el('div', { class: 'sdur', text: idu >= 0 ? (r.t[idu] || '') : '' })
      ]));
    });
    box.appendChild(wrap);
  }

  // ------------------------------------------------------------------ ficha
  var detailIdx = -1;
  function openDetail(i) {
    if (i < 0 || i >= total()) return;
    detailIdx = i;
    var wasOpen = $('#detail').classList.contains('open');
    var m = model(), colors = S.colors[S.sheet.name] || {}, row = S.rows[i];
    var box = $('#dbody'); box.innerHTML = '';
    if (discMode()) fillDisc(box, S.discs[i], m); else {
    var ti = m.cols.indexOf(m.titleCol);
    var big = posterUrl(m, row, true);
    if (m.imgCol) {
      var ph = el('div', { class: 'poster' });
      if (big) ph.appendChild(el('img', { src: big, alt: '' })); else ph.appendChild(el('div', { class: 'noposter', text: t('noPoster') }));
      box.appendChild(ph);
    }
    box.appendChild(el('h2', { class: 'dtitle', text: row.t[ti] || '' }));
    var linkUrl = '';
    m.cols.forEach(function (col, ci) {
      if (col === m.titleCol || col.rol === 'id' || col.rol === 'imagen') return;
      var raw = row.t[ci];
      if (!raw) return;
      var val;
      if (col.rol === 'enlace') {
        linkUrl = /^https?:\/\//i.test(raw) ? raw : 'https://' + raw.replace(/^\/+/, '');
        val = el('a', { class: 'btn', href: linkUrl, target: '_blank', rel: 'noopener', text: /filmaffinity/i.test(linkUrl) ? t('openFA') : t('openLink') });
      } else if (col.rol === 'etiquetas') {
        val = el('div', { class: 'tags big' }); Core.splitTags(raw).forEach(function (g) { val.appendChild(el('span', { class: 'tag', text: g })); });
      } else if (col.colores && colors[col.nombre] && colors[col.nombre][raw]) {
        val = el('div', null, [chip(Core.displayValue(m, row, col), colors[col.nombre][raw], 'big')]);
      } else val = el('div', { class: 'val', text: Core.displayValue(m, row, col) });
      box.appendChild(el('div', { class: 'lbl', text: col.nombre }));
      box.appendChild(val);
    });
    }
    $('#detail').classList.add('open');
    box.scrollTop = 0;
    $('#dcount').textContent = (i + 1) + ' / ' + total();
    $('#dprev').disabled = i === 0; $('#dnext').disabled = i === total() - 1;
    if (!wasOpen) history.pushState({ d: 1 }, '');
  }
  function closeDetail(fromPop) {
    $('#detail').classList.remove('open');
    detailIdx = -1;
    if (!fromPop && history.state && history.state.d) history.back();
  }

  // ------------------------------------------------------------------ filtros
  function openFilters() {
    var m = model(), colors = S.colors[S.sheet.name] || {};
    var box = $('#fbody'); box.innerHTML = '';
    m.cols.filter(function (c) { return c.filtro; }).forEach(function (col) {
      box.appendChild(el('div', { class: 'lbl', text: col.nombre }));
      var wrap = el('div', { class: 'opts' });
      Core.optionList(m, col, discMode() ? Core.discKeyFn(m, Core.discCfg(S.sheet.cfg)) : null).forEach(function (o) {
        var on = S.sel[col.nombre] && S.sel[col.nombre].has(o.key);
        var c = (col.colores && colors[col.nombre]) ? colors[col.nombre][o.key] : null;
        var b = el('button', { class: 'opt' + (on ? ' on' : ''), onclick: function () {
          var set = S.sel[col.nombre] || (S.sel[col.nombre] = new Set());
          if (set.has(o.key)) set.delete(o.key); else set.add(o.key);
          b.classList.toggle('on'); updateFCount();
        } }, [keyLabel(o.key), el('small', { text: ' ' + o.n })]);
        if (c) { b.style.setProperty('--oc', c); b.style.setProperty('--of', Core.contrastFg(c)); b.classList.add('colored'); }
        wrap.appendChild(b);
      });
      box.appendChild(wrap);
    });
    var dupb = el('button', { class: 'opt' + (S.dup ? ' on' : ''), text: t('dupOnly'), onclick: function () { S.dup = !S.dup; dupb.classList.toggle('on'); updateFCount(); } });
    box.appendChild(el('div', { class: 'lbl', text: t('sort') }));
    var so = el('select', { class: 'sel', onchange: function () { S.sort = so.value; updateFCount(); } });
    [['excel', 'sortExcel'], ['az', 'sortAZ'], ['za', 'sortZA'], ['new', 'sortNew']].forEach(function (p) { so.appendChild(el('option', { value: p[0], text: t(p[1]) })); });
    so.value = S.sort;
    box.appendChild(so);
    if (!discMode()) { box.appendChild(el('div', { class: 'lbl', text: '' }));
    box.appendChild(dupb); }
    $('#fclear').textContent = t('clear');
    updateFCount();
    $('#filters').classList.add('open');
    history.pushState({ f: 1 }, '');
  }
  function updateFCount() {
    var m = model();
    var fr = Core.filterRows(m, S);
    var n = discMode() ? Core.buildDiscs(m, fr, Core.discCfg(S.sheet.cfg), 'excel').length : fr.length;
    $('#fshow').textContent = discMode() ? t('show', { n: n }).replace(/resultados|resultats/, t('discs').split(' ')[3]) : t('show', { n: n });
  }
  function closeFilters(fromPop) {
    $('#filters').classList.remove('open');
    render();
    if (!fromPop && history.state && history.state.f) history.back();
  }

  // ------------------------------------------------------------------ menu
  function openMenu() {
    var mn = $('#menu'); mn.innerHTML = '';
    var items = [
      S.needLogin ? [t('login'), function () { closeMenu(); login(); }] : null,
      [t('refresh'), function () { closeMenu(); doLoad(true); }],
      [t('theme') + ': ' + t(theme === 'auto' ? 'themeAuto' : theme === 'light' ? 'themeLight' : 'themeDark'), function () {
        theme = theme === 'auto' ? 'light' : theme === 'light' ? 'dark' : 'auto'; ls('gm.theme', theme); applyTheme(); openMenu();
      }],
      [t('lang') + ': ' + (lang === 'ca' ? 'Català' : 'Castellano'), function () {
        lang = lang === 'ca' ? 'es' : 'ca'; langExplicit = lang; ls('gm.lang', lang); closeMenu(); render();
      }],
      [t('logout'), function () { closeMenu(); logout(); }]
    ];
    items.filter(Boolean).forEach(function (it) { mn.appendChild(el('button', { class: 'mi', text: it[0], onclick: it[1] })); });
    mn.classList.add('open'); $('#scrim').classList.add('open');
  }
  function closeMenu() { $('#menu').classList.remove('open'); $('#scrim').classList.remove('open'); }

  // ------------------------------------------------------------------ arranque
  function showLogin(msg) {
    $('#app').style.display = 'none';
    var l = $('#login'); l.style.display = 'flex';
    $('#lmsg').textContent = msg || '';
    $('#lhelp').textContent = t('loginHelp');
    var b = $('#lbtn'); b.textContent = t('login');
    b.onclick = function () { if (!CFG.clientId || /PEGA/i.test(CFG.clientId)) { $('#lmsg').textContent = t('notConfigured'); return; } login(); };
  }
  async function doLoad(force) {
    if (force) { S.thumbs = {}; S.forceThumbs = true; }
    try {
      $('#login').style.display = 'none'; $('#app').style.display = '';
      if (!CFG.colecciones.length || force) { try { await loadIndex(); } catch (e) { if (e.code === 'NEEDLOGIN' || !CFG.colecciones.length) throw e; } }
      await loadCollection(force);
    } catch (e) {
      if (e.code === 'NEEDLOGIN') { showLogin(); return; }
      setBusy(null);
      showError(t('errFile') + ': ' + (e.message || e));
    }
  }
  async function start() {
    applyTheme();
    if (!lang) lang = (navigator.language || 'es').toLowerCase().indexOf('ca') === 0 ? 'ca' : 'es';
    $('#q').addEventListener('input', function () { S.q = this.value; clearTimeout(start.tm); start.tm = setTimeout(function () { render(); }, 120); });
    $('#fbtn').onclick = openFilters;
    $('#fdone').onclick = function () { closeFilters(); };
    $('#fshow').onclick = function () { closeFilters(); };
    $('#fclear').onclick = function () { S.sel = {}; S.dup = false; openFilters(); };
    $('#dclose').onclick = function () { closeDetail(); };
    $('#dprev').onclick = function () { openDetailKeep(detailIdx - 1); };
    $('#dnext').onclick = function () { openDetailKeep(detailIdx + 1); };
    $('#mbtn').onclick = openMenu;
    $('#scrim').onclick = closeMenu;
    $('#colsel').onchange = function () { S.colId = this.value; ls('gm.col', S.colId); S.sheet = null; S.q = ''; S.sel = {}; $('#q').value = ''; doLoad(false); };
    window.addEventListener('popstate', function () {
      if ($('#detail').classList.contains('open')) closeDetail(true);
      else if ($('#filters').classList.contains('open')) closeFilters(true);
    });
    var sx = 0;
    $('#detail').addEventListener('touchstart', function (e) { sx = e.changedTouches[0].clientX; }, { passive: true });
    $('#detail').addEventListener('touchend', function (e) {
      var dx = e.changedTouches[0].clientX - sx;
      if (Math.abs(dx) > 90) openDetailKeep(detailIdx + (dx < 0 ? 1 : -1));
    }, { passive: true });
    try { await handleRedirect(); } catch (e) { showLogin(String(e.message || e)); return; }
    if (!tok) { showLogin(); return; }
    doLoad(false);
  }
  function openDetailKeep(i) { openDetail(i); }

  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(function () { });
  start();
})();
