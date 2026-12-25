/* core.js - lectura de .xlsx, modelo de datos, filtros y colores.
   Sin dependencias; funciona en el navegador y en Node (para pruebas). */
(function (root) {
  'use strict';

  var MESES = ['Gener', 'Febrer', 'Març', 'Abril', 'Maig', 'Juny', 'Juliol', 'Agost', 'Setembre', 'Octubre', 'Novembre', 'Desembre'];
  var SD = '(sin dato)', ST = '(sin etiquetas)';
  var SOFT = ['#F9C6C9', '#BBDEFB', '#D1C4E9', '#FFE0B2', '#B2EBF2', '#FFF9C4', '#C8E6C9', '#F8BBD0', '#DCEDC8', '#FFCCBC', '#CFD8DC', '#E1BEE7'];

  // ------------------------------------------------------------ utilidades
  function unesc(s) {
    return String(s)
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&#x([0-9a-fA-F]+);/g, function (m, n) { return String.fromCodePoint(parseInt(n, 16)); })
      .replace(/&#(\d+);/g, function (m, n) { return String.fromCodePoint(parseInt(n, 10)); })
      .replace(/&amp;/g, '&');
  }
  function norm(s) {
    s = (s == null ? '' : String(s));
    if (!s) return '';
    return s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
  }
  function colIndex(letters) {
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }
  function attr(s, name) {
    var m = new RegExp('(?:^|\\s)' + name + '="([^"]*)"').exec(s);
    return m ? unesc(m[1]) : null;
  }
  function utf8(u8) { return new TextDecoder('utf-8').decode(u8); }

  // ------------------------------------------------------------ zip
  async function inflateRaw(u8) {
    var ds = new DecompressionStream('deflate-raw');
    var stream = new Blob([u8]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  function openZip(buf) {
    var u8 = new Uint8Array(buf);
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var i = u8.length - 22;
    while (i >= 0 && dv.getUint32(i, true) !== 0x06054b50) i--;
    if (i < 0) throw new Error('No es un archivo .xlsx valido (zip).');
    var count = dv.getUint16(i + 10, true);
    var p = dv.getUint32(i + 16, true);
    var entries = {};
    for (var n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      var method = dv.getUint16(p + 10, true);
      var csize = dv.getUint32(p + 20, true);
      var nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      var lho = dv.getUint32(p + 42, true);
      var name = utf8(u8.subarray(p + 46, p + 46 + nlen));
      entries[name] = { method: method, csize: csize, lho: lho };
      p += 46 + nlen + elen + clen;
    }
    return {
      has: function (name) { return !!entries[name]; },
      text: async function (name) {
        var e = entries[name];
        if (!e) return null;
        var nl = dv.getUint16(e.lho + 26, true), el = dv.getUint16(e.lho + 28, true);
        var start = e.lho + 30 + nl + el;
        var data = u8.subarray(start, start + e.csize);
        if (e.method === 0) return utf8(data);
        return utf8(await inflateRaw(data));
      }
    };
  }

  // ------------------------------------------------------------ xlsx
  function isDateFmt(id, code) {
    if ((id >= 14 && id <= 17) || id === 22 || (id >= 27 && id <= 36) || (id >= 50 && id <= 58)) return true;
    if (code) {
      var c = code.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
      return /[dmy]/i.test(c) && !/^general$/i.test(c.trim());
    }
    return false;
  }
  function parseSharedStrings(xml) {
    var out = [];
    if (!xml) return out;
    var re = /<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g, m;
    while ((m = re.exec(xml))) {
      var body = (m[1] || '').replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
      var txt = '', tr = /<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g, t;
      while ((t = tr.exec(body))) txt += unesc(t[1] || '');
      out.push(txt);
    }
    return out;
  }
  function parseStyles(xml) {
    var dateXf = [];
    if (!xml) return dateXf;
    var custom = {};
    var nf = /<numFmt\b[^>]*>/g, m;
    while ((m = nf.exec(xml))) {
      var id = attr(m[0], 'numFmtId'), code = attr(m[0], 'formatCode');
      if (id != null) custom[id] = code;
    }
    var cx = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (cx) {
      var xr = /<xf\b[^>]*>/g, x;
      while ((x = xr.exec(cx[1]))) {
        var nid = parseInt(attr(x[0], 'numFmtId') || '0', 10);
        dateXf.push(isDateFmt(nid, custom[String(nid)]));
      }
    }
    return dateXf;
  }
  function parseSheet(xml, shared, dateXf, linkTargets) {
    var rows = [], links = {};
    var re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(xml))) {
      var a = m[1], body = m[2] || '';
      var ref = attr(a, 'r');
      if (!ref) continue;
      var mm = /^([A-Z]+)(\d+)$/.exec(ref);
      if (!mm) continue;
      var c = colIndex(mm[1]), r = parseInt(mm[2], 10) - 1;
      var t = attr(a, 't'), s = attr(a, 's');
      var val = null;
      var vm = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body);
      if (t === 'inlineStr') {
        var txt = '', tr = /<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g, tt;
        while ((tt = tr.exec(body))) txt += unesc(tt[1] || '');
        val = txt;
      } else if (vm) {
        var raw = unesc(vm[1]);
        if (t === 's') val = shared[parseInt(raw, 10)];
        else if (t === 'str') val = raw;
        else if (t === 'b') val = raw === '1' ? 'TRUE' : 'FALSE';
        else if (t === 'e') val = null;
        else {
          var num = parseFloat(raw);
          if (!isNaN(num)) val = (s != null && dateXf[parseInt(s, 10)]) ? { d: num } : num;
        }
      }
      if (val === null || val === undefined) continue;
      while (rows.length <= r) rows.push([]);
      rows[r][c] = val;
    }
    var hr = /<hyperlink\b[^>]*>/g, h;
    while ((h = hr.exec(xml))) {
      var href = attr(h[0], 'ref'), rid = attr(h[0], 'r:id');
      if (href && rid && linkTargets[rid]) links[href.split(':')[0]] = linkTargets[rid];
    }
    return { rows: rows, links: links };
  }
  async function readWorkbook(buf) {
    var zip = openZip(buf);
    var wb = await zip.text('xl/workbook.xml');
    if (!wb) throw new Error('Falta xl/workbook.xml');
    var relsXml = await zip.text('xl/_rels/workbook.xml.rels') || '';
    var relMap = {}, rr = /<Relationship\b[^>]*>/g, m;
    while ((m = rr.exec(relsXml))) { var id = attr(m[0], 'Id'), tg = attr(m[0], 'Target'); if (id && tg) relMap[id] = tg; }
    var shared = parseSharedStrings(await zip.text('xl/sharedStrings.xml'));
    var dateXf = parseStyles(await zip.text('xl/styles.xml'));
    var sheets = [], sr = /<sheet\b[^>]*>/g;
    while ((m = sr.exec(wb))) {
      var name = attr(m[0], 'name'), rid = attr(m[0], 'r:id'), state = attr(m[0], 'state');
      var tg2 = relMap[rid];
      if (!name || !tg2) continue;
      var path = tg2.charAt(0) === '/' ? tg2.substring(1) : 'xl/' + tg2;
      var xml = await zip.text(path);
      if (!xml) continue;
      var linkTargets = {};
      var relPath = path.replace(/([^\/]+)$/, '_rels/$1.rels');
      var rx = await zip.text(relPath);
      if (rx) {
        var rr2 = /<Relationship\b[^>]*>/g, q;
        while ((q = rr2.exec(rx))) {
          var qi = attr(q[0], 'Id'), qt = attr(q[0], 'Target'), qm = attr(q[0], 'TargetMode');
          if (qi && qt && qm === 'External') linkTargets[qi] = qt;
        }
      }
      var ps = parseSheet(xml, shared, dateXf, linkTargets);
      sheets.push({ name: name, hidden: state === 'hidden' || state === 'veryHidden', rows: ps.rows, links: ps.links });
    }
    return { sheets: sheets };
  }

  // ------------------------------------------------------------ texto de celdas
  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function serialToDate(n) { return new Date(Math.round((Math.floor(n) - 25569) * 86400000)); }
  function isoDate(n) { var d = serialToDate(n); return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate()); }
  function fmtFecha(t) {
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(t || '');
    return m ? m[3] + '/' + m[2] + '/' + m[1] : (t || '');
  }
  function cellText(v, col) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'object' && v.d !== undefined) {
      if (col.rol === 'mesany') { var d = serialToDate(v.d); return MESES[d.getUTCMonth()] + ' ' + d.getUTCFullYear(); }
      return isoDate(v.d);
    }
    if (typeof v === 'number') {
      if (col.rol === 'mesany' && v > 20000 && v < 80000) { var d2 = serialToDate(v); return MESES[d2.getUTCMonth()] + ' ' + d2.getUTCFullYear(); }
      if (col.rol === 'fecha' && v > 20000 && v < 80000) return isoDate(v);
      return Number.isInteger(v) ? String(v) : String(v);
    }
    return String(v).trim();
  }

  // ------------------------------------------------------------ modelo
  function parseCfg(text) {
    if (!text) return null;
    try { return JSON.parse(text.replace(/^﻿/, '')); } catch (e) { return null; }
  }
  function findListValues(listRows, tabla) {
    if (!listRows) return [];
    var key = norm(tabla);
    for (var r = 0; r < listRows.length; r++) {
      var row = listRows[r] || [];
      for (var c = 0; c < row.length; c++) {
        if (typeof row[c] === 'string' && norm(row[c]) === key) {
          var out = [];
          for (var rr = r + 1; rr < listRows.length; rr++) {
            var v = (listRows[rr] || [])[c];
            if (v === undefined || v === null || String(v).trim() === '') break;
            out.push(typeof v === 'object' ? '' : String(v).trim());
          }
          return out.filter(Boolean);
        }
      }
    }
    return [];
  }
  function buildSheetModel(sheet, cfgSheet, listRows) {
    var rows = sheet.rows, header = rows[0] || [];
    var cc = {};
    if (cfgSheet && cfgSheet.columnas) cfgSheet.columnas.forEach(function (c) { cc[norm(c.nombre)] = c; });
    var cols = [];
    for (var j = 0; j < header.length; j++) {
      var h = header[j];
      if (h === undefined || h === null || String(h).trim() === '') continue;
      var nombre = String(h).trim();
      var c = cc[norm(nombre)] || null;
      var col = {
        nombre: nombre, idx: j, rol: (c && c.rol) ? String(c.rol) : 'texto', filtro: !!(c && c.filtro),
        tabla: (c && c.tabla) || '', valores: (c && c.valores) ? c.valores.map(String) : [],
        grid: c && c.grid !== undefined ? !!c.grid : true, colores: !!(c && c.colores),
        paleta: (c && c.paleta) || {}, align: ((c && c.alinear) || '').toLowerCase(), fmt: ((c && c.formato) || '').toLowerCase(),
        items: [], itemSet: {}, tablaOk: false
      };
      cols.push(col);
    }
    if (!cfgSheet || !cfgSheet.columnas) {
      if (cols.length && /^(id|codi|codigo|código)$/i.test(cols[0].nombre)) cols[0].rol = 'id';
    }
    if (!cols.some(function (c) { return c.rol === 'titulo'; })) {
      var f = cols.filter(function (c) { return c.rol === 'texto'; })[0];
      if (f) f.rol = 'titulo';
    }
    cols.forEach(function (c) {
      var items = [];
      if (c.tabla) { items = findListValues(listRows, c.tabla); if (items.length) c.tablaOk = true; }
      if (!items.length && c.valores.length) items = c.valores.slice();
      c.items = items;
      items.forEach(function (it) { c.itemSet[String(it).toLowerCase()] = String(it); });
    });
    var out = [];
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r) continue;
      var t = [], raw = [], any = false;
      cols.forEach(function (col) {
        var v = r[col.idx];
        var txt = cellText(v, col);
        if (col.rol === 'enlace' && sheet.links && sheet.links[colLetter(col.idx) + (i + 1)] && !/^https?:/i.test(txt)) txt = sheet.links[colLetter(col.idx) + (i + 1)];
        if (txt !== '') any = true;
        t.push(txt);
        raw.push((col.rol === 'numero' || col.rol === 'id') && typeof v === 'number' ? v : (txt !== '' && !isNaN(Number(txt)) && (col.rol === 'numero' || col.rol === 'id') ? Number(txt) : null));
      });
      if (!any) continue;
      out.push({ n: i + 1, t: t, raw: raw, s: '', dup: false });
    }
    var model = { name: sheet.name, cols: cols, rows: out };
    model.titleCol = cols.filter(function (c) { return c.rol === 'titulo'; })[0] || cols[0] || null;
    model.imgCol = cols.filter(function (c) { return c.rol === 'imagen'; })[0] || null;
    model.linkCol = cols.filter(function (c) { return c.rol === 'enlace'; })[0] || null;
    model.etqCol = cols.filter(function (c) { return c.rol === 'etiquetas'; })[0] || null;
    // texto/etiquetas: unir variantes de mayusculas/espacios (p. ej. "New age" y "New Age") bajo la grafia mas frecuente
    cols.forEach(function (col, ci) {
      if (col.rol !== 'texto' && col.rol !== 'etiquetas' && col.rol !== 'corto') return;
      var votes = {};
      out.forEach(function (row) {
        var parts = col.rol === 'etiquetas' ? splitTags(row.t[ci]) : [String(row.t[ci] || '').trim()];
        parts.forEach(function (p) { if (!p) return; var k = p.toLowerCase(); (votes[k] = votes[k] || {})[p] = (votes[k][p] || 0) + 1; });
      });
      var canon = {};
      Object.keys(votes).forEach(function (k) {
        var best = null, bn = -1; Object.keys(votes[k]).forEach(function (v) { if (votes[k][v] > bn) { bn = votes[k][v]; best = v; } });
        canon[k] = best;
      });
      col.canon = canon;
    });
    var cnt = {};
    out.forEach(function (row) {
      row.s = norm(row.t.join(' '));
      if (model.titleCol) { var k = norm(row.t[cols.indexOf(model.titleCol)]); row.k = k; if (k) cnt[k] = (cnt[k] || 0) + 1; }
    });
    out.forEach(function (row) { row.dup = !!(row.k && cnt[row.k] > 1); });
    return model;
  }
  function colLetter(i) {
    var s = '';
    i++;
    while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }

  // ------------------------------------------------------------ claves / filtros
  function splitTags(t) {
    var seen = {}, out = [];
    String(t || '').split(/[,;]/).forEach(function (p) { var s = p.trim(); if (s && !seen[s]) { seen[s] = 1; out.push(s); } });
    return out;
  }
  function rowKeys(model, row, col) {
    var ci = model.cols.indexOf(col);
    var t = row.t[ci] || '';
    var cn = col.canon;
    if (col.rol === 'etiquetas') { var tags = splitTags(t); return tags.length ? tags.map(function (g) { return (cn && cn[g.toLowerCase()]) || g; }) : [ST]; }
    if (col.rol === 'mesany' || col.rol === 'fecha') { var m = /(\d{4})/.exec(t); return [m ? m[1] : SD]; }
    if (col.rol === 'lista' && col.tablaOk) {
      var x = t.trim().toLowerCase();
      return [x && col.itemSet[x] !== undefined ? col.itemSet[x] : SD];
    }
    var tt = t.trim();
    return [tt === '' ? SD : ((cn && cn[tt.toLowerCase()]) || tt)];
  }
  function optionList(model, col, groupFn) {
    var counts = {}, seen = {};
    model.rows.forEach(function (r) {
      var g = groupFn ? groupFn(r) : null;
      rowKeys(model, r, col).forEach(function (k) {
        if (g !== null) { var sk = k + '\u0001' + g; if (seen[sk]) return; seen[sk] = 1; }
        counts[k] = (counts[k] || 0) + 1;
      });
    });
    var keys = Object.keys(counts);
    var special = [SD, ST];
    var normal = keys.filter(function (k) { return special.indexOf(k) < 0; });
    var allNum = normal.every(function (k) { return /^\d+$/.test(k); });
    if (col.rol === 'mesany' || col.rol === 'fecha') normal.sort().reverse();
    else if (allNum) normal.sort(function (a, b) { return Number(a) - Number(b); });
    else normal.sort(function (a, b) { return a.toLowerCase().localeCompare(b.toLowerCase()); });
    special.forEach(function (s) { if (counts[s]) normal.push(s); });
    return normal.map(function (k) { return { key: k, n: counts[k] }; });
  }
  function filterRows(model, st) {
    var q = norm(st.q || ''), res = [];
    var selCols = Object.keys(st.sel || {}).filter(function (k) { return st.sel[k] && st.sel[k].size; });
    for (var i = 0; i < model.rows.length; i++) {
      var r = model.rows[i];
      if (q && r.s.indexOf(q) < 0) continue;
      if (st.dup && !r.dup) continue;
      var ok = true;
      for (var s = 0; s < selCols.length; s++) {
        var col = model.cols.filter(function (c) { return c.nombre === selCols[s]; })[0];
        if (!col) continue;
        var keys = rowKeys(model, r, col), hit = false;
        for (var k = 0; k < keys.length; k++) if (st.sel[selCols[s]].has(keys[k])) { hit = true; break; }
        if (!hit) { ok = false; break; }
      }
      if (ok) res.push(r);
    }
    return res;
  }
  function sortRows(model, rows, how) {
    var ti = model.titleCol ? model.cols.indexOf(model.titleCol) : 0;
    var a = rows.slice();
    if (how === 'az') a.sort(function (x, y) { return (x.t[ti] || '').toLowerCase().localeCompare((y.t[ti] || '').toLowerCase()); });
    else if (how === 'za') a.sort(function (x, y) { return (y.t[ti] || '').toLowerCase().localeCompare((x.t[ti] || '').toLowerCase()); });
    else if (how === 'new') a.sort(function (x, y) { return y.n - x.n; });
    return a;
  }


  // ------------------------------------------------------------ modo discos (musica): una fila = una cancion, se agrupan por disco
  function discCfg(cfgSheet) {
    var d = cfgSheet && cfgSheet.discos;
    if (!d) return null;
    return {
      artista: d.artista || 'Artista', disco: d.disco || 'Disco', cd: d.cd || 'Nº disco', pista: d.pista || 'Pista',
      duracion: d.duracion || 'Duración', grupo: d.grupo || 'Grupo', genero: d.genero || 'Género', ano: d.ano || 'Año', valoracion: d.valoracion || 'Valoración'
    };
  }
  function colIdx(model, name) {
    var k = norm(name);
    for (var i = 0; i < model.cols.length; i++) if (norm(model.cols[i].nombre) === k) return i;
    return -1;
  }
  function cellOf(row, i) { return i >= 0 ? (row.t[i] || '') : ''; }
  function discKeyFn(model, dc) {
    var ia = colIdx(model, dc.artista), id = colIdx(model, dc.disco), ig = colIdx(model, dc.grupo);
    return function (row) { var g = cellOf(row, ig); return g ? 'g:' + g : norm(cellOf(row, ia)) + '|' + norm(cellOf(row, id)); };
  }
  function numOf(s) { var m = /^\s*(\d+)/.exec(s || ''); return m ? parseInt(m[1], 10) : 0; }
  function buildDiscs(model, matched, dc, how) {
    var kf = discKeyFn(model, dc);
    var ia = colIdx(model, dc.artista), id = colIdx(model, dc.disco), ic = colIdx(model, dc.cd), ip = colIdx(model, dc.pista);
    var ig = colIdx(model, dc.genero), iy = colIdx(model, dc.ano);
    var ii = model.imgCol ? model.cols.indexOf(model.imgCol) : -1;
    var hit = new Set(); matched.forEach(function (r) { hit.add(r); });
    var map = {}, order = [];
    model.rows.forEach(function (r) {
      var k = kf(r), d = map[k];
      if (!d) { d = map[k] = { key: k, artista: cellOf(r, ia), disco: cellOf(r, id), songs: [], hit: new Set(), cover: '', ano: '', generos: [], artistas: [], first: r.n, last: r.n }; order.push(d); }
      d.songs.push(r);
      var an = norm(cellOf(r, ia)); if (an && d.artistas.indexOf(an) < 0) d.artistas.push(an);
      if (hit.has(r)) d.hit.add(r);
      if (!d.cover && ii >= 0) d.cover = cellOf(r, ii);
      if (!d.ano) { var y = numOf(cellOf(r, iy)); if (y) d.ano = String(y); }
      var g = cellOf(r, ig).trim(); if (g && d.generos.indexOf(g) < 0) d.generos.push(g);
      if (r.n > d.last) d.last = r.n;
    });
    var out = order.filter(function (d) { return d.hit.size > 0; });
    out.forEach(function (d) { d.multi = d.artistas.length > 1; });
    out.forEach(function (d) {
      d.songs.sort(function (a, b) {
        return (numOf(cellOf(a, ic)) || 1) - (numOf(cellOf(b, ic)) || 1) || numOf(cellOf(a, ip)) - numOf(cellOf(b, ip)) || a.n - b.n;
      });
    });
    var cmp = function (x, y) { return (x.artista || '').toLowerCase().localeCompare((y.artista || '').toLowerCase()) || (x.disco || '').toLowerCase().localeCompare((y.disco || '').toLowerCase()); };
    if (how === 'az') out.sort(cmp);
    else if (how === 'za') out.sort(function (x, y) { return cmp(y, x); });
    else if (how === 'new') out.sort(function (x, y) { return y.last - x.last; });
    return out;
  }

  // ------------------------------------------------------------ colores
  function buildColorMaps(model, iniColors, excelName) {
    var user = {};
    if (iniColors) {
      var want = String(excelName || '').toLowerCase();
      var keys = Object.keys(iniColors);
      var hit = keys.filter(function (k) { var kk = k.toLowerCase().replace(/\//g, '\\'); return kk.split('\\').pop() === want; })[0];
      if (hit) user = iniColors[hit] || {};
    }
    var maps = {};
    model.cols.forEach(function (col, ci) {
      if (!col.colores) return;
      var map = {};
      Object.keys(col.paleta || {}).forEach(function (k) { map[k] = col.paleta[k]; });
      var u = user[col.nombre];
      if (u) Object.keys(u).forEach(function (k) { map[k] = u[k]; });
      var vals = col.items.slice();
      if (!col.tablaOk) model.rows.forEach(function (r) { var t = (r.t[ci] || '').trim(); if (t && vals.indexOf(t) < 0) vals.push(t); });
      vals.forEach(function (v) { if (!map[v]) map[v] = SOFT[Object.keys(map).length % SOFT.length]; });
      maps[col.nombre] = map;
    });
    return maps;
  }
  function contrastFg(hex) {
    var h = String(hex || '#ffffff').replace('#', '');
    var r = parseInt(h.substr(0, 2), 16), g = parseInt(h.substr(2, 2), 16), b = parseInt(h.substr(4, 2), 16);
    return (0.299 * r + 0.587 * g + 0.114 * b) < 140 ? '#ffffff' : '#000000';
  }
  function fmtEuro(n) {
    var s = Math.abs(n).toFixed(2).replace('.', ',');
    var p = s.split(',');
    p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    return (n < 0 ? '-' : '') + p[0] + ',' + p[1] + ' €';
  }
  function displayValue(model, row, col) {
    var ci = model.cols.indexOf(col), t = row.t[ci] || '';
    if (col.fmt === 'euro' && row.raw[ci] !== null && row.raw[ci] !== undefined) return fmtEuro(row.raw[ci]);
    if (col.rol === 'fecha') return fmtFecha(t);
    return t;
  }

  var api = {
    SD: SD, ST: ST, readWorkbook: readWorkbook, parseCfg: parseCfg, buildSheetModel: buildSheetModel,
    rowKeys: rowKeys, optionList: optionList, filterRows: filterRows, sortRows: sortRows,
    buildColorMaps: buildColorMaps, contrastFg: contrastFg, displayValue: displayValue, splitTags: splitTags, norm: norm, fmtFecha: fmtFecha,
    discCfg: discCfg, colIdx: colIdx, discKeyFn: discKeyFn, buildDiscs: buildDiscs
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.GMCore = api;
})(typeof self !== 'undefined' ? self : this);
