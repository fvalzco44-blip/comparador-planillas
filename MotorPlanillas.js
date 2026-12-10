/* ============================================================
   MotorPlanillas.js — comparación Planillas Excel vs Odoo
   Dentro del navegador, sin servidor ni dependencias externas.
   La macro del Excel nunca se ejecuta ni se modifica desde acá.
   ============================================================ */
(function (global) {
  'use strict';

  var LEGADO = global.MotorRemitos && global.MotorRemitos._interno ? global.MotorRemitos._interno : null;

  // ---------- utilidades ----------
  function $(id) { return document.getElementById(id); }
  function esc(t) {
    return String(t == null ? '' : t).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function reparar(t) {
    var s = String(t == null ? '' : t);
    if (!/[\u00C2\u00C3][\u0080-\u00BF]/.test(s)) { return s; }
    var b = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) { b[i] = s.charCodeAt(i) & 255; }
    try { return new TextDecoder('utf-8', { fatal: true }).decode(b); } catch (e) { return s; }
  }
  function norm(t) {
    var s = reparar(t).normalize('NFD').replace(/\p{Mn}/gu, '').toUpperCase();
    return s.replace(/[^A-Z0-9]+/g, ' ').replace(/\s+/g, ' ').trim();
  }
  function num(v) {
    if (v == null) { return null; }
    if (typeof v === 'number') { return isFinite(v) ? v : null; }
    var t = String(v).trim().replace(/\s/g, '');
    if (t === '') { return null; }
    var m = /^([\d.,]+)(?:\/([\d.,]+))?$/.exec(t);
    if (!m) { return null; }
    function one(x) {
      var p = x.lastIndexOf('.'), c = x.lastIndexOf(',');
      if (p >= 0 && c >= 0) { return c > p ? x.replace(/\./g, '').replace(/,/g, '.') : x.replace(/,/g, ''); }
      if (c >= 0) { return x.replace(/,/g, '.'); }
      // Solo tratar punto como separador de miles cuando hay 2+ grupos (1.234.567).
      // Un solo grupo (0.598, 1.794) es decimal; evitar convertir gramos a miles de kg.
      if (p >= 0 && /^\d{1,3}(\.\d{3}){2,}$/.test(x)) { return x.replace(/\./g, ''); }
      return x;
    }
    var n = parseFloat(one(m[1]));
    return isNaN(n) ? null : n;
  }
  function fmt(n) {
    if (n == null) { return ''; }
    var v = Number(n);
    if (!isFinite(v)) { return ''; }
    var s = v.toFixed(3).replace(/0+$/, '').replace(/\.$/, '');
    if (s === '-0') { s = '0'; }
    return s.replace('.', ',');
  }
  function uni(t) {
    var s = norm(t);
    if (!s) { return ''; }
    var mapa = { 'UN': 'UN', 'UNIDAD': 'UN', 'UNIDADES': 'UN', 'UNID': 'UN',
      'KG': 'KG', 'KGS': 'KG', 'KILO': 'KG', 'KILOS': 'KG', 'KGR': 'KG',
      'L': 'L', 'LT': 'L', 'LTS': 'L', 'LITRO': 'L', 'LITROS': 'L',
      'GR': 'GR', 'GRS': 'GR', 'GRAMO': 'GR', 'GRAMOS': 'GR',
      'ML': 'ML' };
    return s.split('/').map(function (p) { return mapa[p] || p; }).sort().join('/');
  }
  function fecha(t) {
    var s = String(t == null ? '' : t).trim();
    if (!s) { return ''; }
    if (typeof t === 'number' || /^\d{5}(\.\d+)?$/.test(s)) {
      var d = new Date(Date.UTC(1899, 11, 30) + Math.floor(Number(t)) * 86400000);
      return d.toISOString().slice(0, 10);
    }
    var m = /^(\d{1,4})[\s\/\-.](\d{1,2})[\s\/\-.](\d{1,4})$/.exec(s);
    if (!m) { return norm(s); }
    var a = +m[1], b = +m[2], c = +m[3], anio, mes, dia;
    if (m[1].length === 4) { anio = a; mes = b; dia = c; }
    else { anio = c < 100 ? 2000 + c : c; dia = a; mes = b; }
    if (mes < 1 || mes > 12 || dia < 1 || dia > 31) { return norm(s); }
    return anio + '-' + ('0' + mes).slice(-2) + '-' + ('0' + dia).slice(-2);
  }
  function dos(n) { return (n < 10 ? '0' : '') + n; }
  function hoy() {
    var d = new Date();
    return d.getFullYear() + '-' + dos(d.getMonth() + 1) + '-' + dos(d.getDate());
  }

  // ---------- ZIP / XLSX genérico ----------
  function u16(dv, o) { return dv.getUint16(o, true); }
  function u32(dv, o) { return dv.getUint32(o, true); }
  async function descomprimir(data, modo) {
    var ds = new DecompressionStream(modo);
    var rd = new Blob([data]).stream().pipeThrough(ds).getReader();
    var partes = [], total = 0;
    for (;;) {
      var r = await rd.read();
      if (r.done) { break; }
      if (r.value && r.value.length) { partes.push(r.value); total += r.value.length; }
    }
    var out = new Uint8Array(total), off = 0;
    for (var i = 0; i < partes.length; i++) { out.set(partes[i], off); off += partes[i].length; }
    return out;
  }
  async function inflar(data) {
    var intentos = ['deflate-raw', 'deflate'];
    for (var i = 0; i < intentos.length; i++) {
      try { return await descomprimir(intentos[i] === 'deflate-raw' ? data : data.subarray(2), intentos[i]); }
      catch (e) { /* siguiente */ }
    }
    return null;
  }
  async function leerZip(buffer) {
    var u8 = new Uint8Array(buffer), dv = new DataView(buffer), eocd = -1;
    for (var i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i--) {
      if (u32(dv, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) { throw new Error('El archivo no es un XLSX válido.'); }
    var cant = u16(dv, eocd + 10), off = u32(dv, eocd + 16), ent = {};
    var dec = new TextDecoder('utf-8');
    for (var n = 0; n < cant; n++) {
      if (u32(dv, off) !== 0x02014b50) { break; }
      var metodo = u16(dv, off + 10), csize = u32(dv, off + 20);
      var nl = u16(dv, off + 28), xl = u16(dv, off + 30), cl = u16(dv, off + 32);
      var lo = u32(dv, off + 42);
      ent[dec.decode(u8.subarray(off + 46, off + 46 + nl))] = { metodo: metodo, csize: csize, lo: lo };
      off += 46 + nl + xl + cl;
    }
    return {
      texto: async function (nombre) {
        var e = ent[nombre];
        if (!e) { return null; }
        var nl2 = u16(dv, e.lo + 26), xl2 = u16(dv, e.lo + 28);
        var ini = e.lo + 30 + nl2 + xl2;
        var crudo = u8.subarray(ini, ini + e.csize);
        var bytes = e.metodo === 0 ? crudo : (e.metodo === 8 ? await inflar(crudo) : null);
        return bytes ? new TextDecoder('utf-8').decode(bytes) : null;
      }
    };
  }
  function entidades(s) {
    return String(s).replace(/&#x([0-9A-Fa-f]+);/g, function (m, h) { return String.fromCodePoint(parseInt(h, 16)); })
      .replace(/&#(\d+);/g, function (m, d) { return String.fromCodePoint(parseInt(d, 10)); })
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');
  }
  function sinTags(s) { return entidades(String(s).replace(/<[^>]*>/g, '')); }
  function atrib(attrs, nombre) {
    var m = new RegExp('\\b' + nombre + '\\s*=\\s*"([^"]*)"').exec(attrs);
    return m ? m[1] : null;
  }
  function letraCol(s) { var n = 0; for (var i = 0; i < s.length; i++) { n = n * 26 + (s.charCodeAt(i) - 64); } return n - 1; }
  function parseHoja(xml, shared) {
    var cel = {}, maxF = 0, maxC = 0, rx = /<c\s+([^>]*?)(\/?)>/g, m;
    while ((m = rx.exec(xml || '')) !== null) {
      var attrs = m[1], auto = m[2] === '/', ref = atrib(attrs, 'r'), inner = '';
      if (!auto) {
        var fin = xml.indexOf('</c>', rx.lastIndex);
        if (fin < 0) { break; }
        inner = xml.slice(rx.lastIndex, fin); rx.lastIndex = fin + 4;
      }
      if (!ref) { continue; }
      var tipo = atrib(attrs, 't'), mv = /<v>([\s\S]*?)<\/v>/.exec(inner), mi = /<is>([\s\S]*?)<\/is>/.exec(inner), val = null;
      if (mv) {
        var crudo = entidades(mv[1]);
        if (tipo === 's') { val = shared[+crudo] != null ? shared[+crudo] : ''; }
        else if (tipo === 'b') { val = crudo === '1'; }
        else if (tipo === 'str' || tipo === 'e') { val = crudo; }
        else { var n = parseFloat(crudo); val = isNaN(n) ? crudo : n; }
      } else if (mi) { val = sinTags(mi[1]); }
      cel[ref] = val;
      var mr = /^([A-Z]+)(\d+)$/.exec(ref);
      if (mr) { maxF = Math.max(maxF, +mr[2]); maxC = Math.max(maxC, letraCol(mr[1])); }
    }
    var filas = [];
    for (var r = 1; r <= maxF; r++) {
      var fila = [];
      for (var c = 0; c <= maxC; c++) {
        var letras = '', x = c + 1;
        while (x > 0) { var rest = (x - 1) % 26; letras = String.fromCharCode(65 + rest) + letras; x = Math.floor((x - 1) / 26); }
        fila.push(cel[letras + r] != null ? cel[letras + r] : null);
      }
      filas.push(fila);
    }
    return filas;
  }
  async function filasExcel(buffer) {
    var zip = await leerZip(buffer);
    var wb = await zip.texto('xl/workbook.xml');
    var rels = await zip.texto('xl/_rels/workbook.xml.rels');
    var sharedXml = await zip.texto('xl/sharedStrings.xml');
    var shared = [];
    if (sharedXml) {
      var rx = /<si>([\s\S]*?)<\/si>/g, m;
      while ((m = rx.exec(sharedXml)) !== null) { shared.push(sinTags(m[1])); }
    }
    var mapa = {}, mr;
    var rxr = /<Relationship\b([^>]*)\/?>/g;
    while ((mr = rxr.exec(rels || '')) !== null) {
      var id = atrib(mr[1], 'Id'), t = atrib(mr[1], 'Target');
      if (id && t) { mapa[id] = t.replace(/^\/?xl\//, '').replace(/^\.\//, ''); }
    }
    var hojas = [];
    var rxh = /<sheet\b([^>]*)\/?>/g;
    while ((mr = rxh.exec(wb || '')) !== null) {
      var nom = atrib(mr[1], 'name'), rid = atrib(mr[1], 'r:id');
      if (nom && rid && mapa[rid]) { hojas.push({ nombre: nom, ruta: 'xl/' + mapa[rid] }); }
    }
    if (!hojas.length) { throw new Error('No se encontraron hojas en el Excel de Odoo.'); }
    var out = [];
    for (var i = 0; i < hojas.length; i++) {
      var xml = await zip.texto(hojas[i].ruta);
      if (!xml) { continue; }
      var filas = parseHoja(xml, shared);
      filas.forEach(function (f) { f._hoja = hojas[i].nombre; });
      out = out.concat(filas);
    }
    return out;
  }

  // ---------- CSV ----------
  function filasCsv(texto) {
    var t = texto.replace(/^\uFEFF/, '');
    var sep = (t.split(';').length > t.split(',').length) ? ';' : ',';
    var filas = [], fila = [], campo = '', comilla = false;
    for (var i = 0; i < t.length; i++) {
      var ch = t[i];
      if (comilla) {
        if (ch === '"' && t[i + 1] === '"') { campo += '"'; i++; }
        else if (ch === '"') { comilla = false; }
        else { campo += ch; }
      } else if (ch === '"') { comilla = true; }
      else if (ch === sep) { fila.push(campo); campo = ''; }
      else if (ch === '\n') { fila.push(campo); filas.push(fila); fila = []; campo = ''; }
      else if (ch !== '\r') { campo += ch; }
    }
    if (campo !== '' || fila.length) { fila.push(campo); filas.push(fila); }
    return filas;
  }

  // ---------- Odoo: mapeo genérico de columnas ----------
  var SINONIMOS = {
    fecha: ['FECHA', 'FECHAENTREGA', 'FECHADEPEDIDO', 'FECHADEENTREGA', 'DATE', 'FECHAENTREGA'],
    reparto: ['REPARTO', 'RUTA', 'REPARTIDOR', 'REPARTOASIGNADO'],
    establecimiento: ['ESTABLECIMIENTO', 'ESCUELA', 'COLEGIO', 'CLIENTE', 'SUCURSAL', 'DESCRIPCIONESTABLECIMIENTO', 'DESTINATARIO'],
    menu: ['MENU', 'TIPOMENU', 'MENUS', 'NOMBREMENU', 'NOMBRECORTOMENU'],
    cupo: ['CUPO', 'CUPOS', 'CUPOSPEDIDO'],
    producto: ['PRODUCTO', 'NOMBREPRODUCTO', 'DESCRIPCIONPRODUCTO', 'DESCRIPCION', 'NOMBRELARGOproducto', 'ITEM', 'ARTICULO'],
    unidad: ['UNIDAD', 'UNIDADDEMEDIDA', 'UM', 'UNIDADMEDIDA', 'UNIDADENTREGA'],
    cantidad: ['CANTIDAD', 'CANT', 'CANTIDADAENTREGAR', 'CANTIDADPEDIDO', 'QUANTITY', 'TOTAL', 'CANTIDADFINAL'],
    extra: ['EXTRA', 'OBSERVACION', 'OBSERVACIONES', 'OBS', 'OBSERVACIONPEDIDO', 'OBSERVACIONREMITO', 'NOTA']
  };
  function detectarEncabezado(filas) {
    var mejor = { fila: -1, score: 0, mapa: {} };
    for (var r = 0; r < Math.min(filas.length, 30); r++) {
      var mapa = {}, score = 0;
      filas[r].forEach(function (v, c) {
        var k = norm(v).replace(/\s+/g, '');
        if (!k) { return; }
        Object.keys(SINONIMOS).forEach(function (campo) {
          if (mapa[campo] != null) { return; }
          if (SINONIMOS[campo].indexOf(k) >= 0) { mapa[campo] = c; score++; }
        });
      });
      if (score > mejor.score) { mejor = { fila: r, score: score, mapa: mapa }; }
    }
    return mejor;
  }
  function filasTabulares(filas, nombre, fechaPorDefecto) {
    // Formato "Lista de Productos XLSX" (matriz): fila 0 headers, fila 1 unidades, datos desde fila 2.
    if ((filas || []).length > 2) {
      var h0 = (filas[0] || []).map(function (x) { return String(x == null ? '' : x).trim(); });
      var u1 = (filas[1] || []).map(function (x) { return String(x == null ? '' : x).trim(); });
      var idxMat = -1, idxObs = -1, idxEst = -1, idxCup = -1, idxExtra = -1;
      h0.forEach(function (txt, i) {
        var n = norm(txt);
        if (n.indexOf('LISTA DE MATERIALES') >= 0) { idxMat = i; }
        else if (n === 'OBSERVACION' || n === 'OBSERVACIONES') { idxObs = i; }
        else if (n === 'ESTABLECIMIENTO') { idxEst = i; }
        else if (n === 'CUPO') { idxCup = i; }
        else if (n === 'EXTRA') { idxExtra = i; }
      });
      if (idxEst >= 0 && idxCup >= 0 && idxMat >= 0) {
        var outM = [];
        var colsProd = [];
        for (var ci = 0; ci < h0.length; ci++) {
          if (ci === idxMat || ci === idxObs || ci === idxEst || ci === idxCup) { continue; }
          var nombreCol = String(h0[ci] || '').trim();
          if (!nombreCol) { continue; }
          colsProd.push({ i: ci, nombre: nombreCol, unidadPdf: String(u1[ci] || '').trim(), esExtra: norm(nombreCol) === 'EXTRA' || idxExtra === ci });
        }
        for (var ri = 2; ri < filas.length; ri++) {
          var row = filas[ri] || [];
          var est = String(row[idxEst] == null ? '' : row[idxEst]).trim();
          if (!est || /^TOTAL GENERAL/i.test(est)) { continue; }
          var menu = idxMat >= 0 ? String(row[idxMat] == null ? '' : row[idxMat]).trim() : '';
          var obs = idxObs >= 0 ? String(row[idxObs] == null ? '' : row[idxObs]).trim() : '';
          var cupo = num(row[idxCup]);
          colsProd.forEach(function (c) {
            var rawVal = row[c.i];
            if (rawVal == null) { return; }
            var txt = String(rawVal).trim();
            if (!txt || txt === '-' || txt === '—') { return; }
            var eqm = /\(([\d.,\s]+)\)/.exec(txt);
            var cantidadEq = eqm ? num(eqm[1]) : null;
            var val = num(txt.replace(/\s*\([^)]*\)/g, ''));
            var productoNombre = c.nombre;
            var extraTxt = obs && obs !== menu ? obs : '';
            if (val == null && c.esExtra) {
              // Extra como texto: "PRODUCTO : 320" / "PRODUCTO X21 GR : 320"
              var mExtra = /^\s*(.+?)\s*:\s*([\d.,]+)\s*$/.exec(txt);
              if (!mExtra) { mExtra = /^\s*(.+?)\s+([\d.,]+)\s*$/.exec(txt); }
              if (mExtra) {
                productoNombre = mExtra[1].trim();
                val = num(mExtra[2]);
              } else if (cupo != null && /[A-ZÁÉÍÓÚÑ]/i.test(txt) && !/^(SI|NO|OK|X|-)$/.test(txt.trim().toUpperCase())) {
                // Texto sin cantidad (ej. "VIANDA SIN TACC"): usar cupo como cantidad.
                productoNombre = txt.trim();
                val = Number(cupo);
              } else {
                extraTxt = extraTxt ? extraTxt + ' | ' + txt : txt;
                return;
              }
            }
            if (val == null) {
              // Algunos Odoo traen "VIANDA SIN TACC" como texto en celda de cantidad.
              if (cupo != null && esViandaGenerica(txt)) { val = Number(cupo); productoNombre = txt.trim(); }
              else { return; }
            }
            var unidadPdfN = norm(c.unidadPdf || '');
            var nombreN = norm(productoNombre || c.nombre || '');
            var unidad = 'UN';
            if (/(?:^|[^A-Z])KG(?![A-Z])/.test(nombreN) || /(?:^| )KG(?:$| )/.test(unidadPdfN) || /^1KG$/.test(unidadPdfN.replace(/ /g,''))) {
              unidad = 'KG';
            } else if (/^(G|GR|GRS|GRAMOS)$/.test(unidadPdfN.replace(/ /g,''))) {
              unidad = 'KG';
              val = val / 1000;
              if (cantidadEq != null) { cantidadEq = cantidadEq / 1000; }
            } else if (/(?:^| )G(?:$| )/.test(unidadPdfN) && !/(?:^| )KG(?:$| )/.test(unidadPdfN)) {
              unidad = 'KG';
              val = val / 1000;
              if (cantidadEq != null) { cantidadEq = cantidadEq / 1000; }
            }
            outM.push({
              fecha: fechaPorDefecto || '',
              reparto: repartoDesdeExcel(est, nombre, menu, cupo) || '',
              reparto_num: '',
              municipio: '',
              establecimiento: est,
              menu: menu,
              cupo: cupo,
              producto: productoNombre,
              columna: c.nombre,
              unidad: unidad,
              unidadPdf: c.unidadPdf,
              cantidad: val,
              cantidadEq: cantidadEq,
              extra: c.esExtra && productoNombre === c.nombre ? String(val) : extraTxt,
              hoja: nombre,
              matriz: true
            });
          });
        }
        if (outM.length) { return outM; }
      }
    }

    var enc = detectarEncabezado(filas);
    if (enc.score < 3) { throw new Error('No pude identificar las columnas del archivo de Odoo (' + nombre + ').'); }
    var out = [];
    for (var r = enc.fila + 1; r < filas.length; r++) {
      var f = filas[r];
      if (!f || f.every(function (v) { return v == null || v === ''; })) { continue; }
      function v(campo) { var i = enc.mapa[campo]; return i == null ? null : f[i]; }
      var producto = String(v('producto') == null ? '' : v('producto')).trim();
      var establecimiento = String(v('establecimiento') == null ? '' : v('establecimiento')).trim();
      var cant = num(v('cantidad'));
      if (!producto || !establecimiento || cant == null) { continue; }
      out.push({
        fecha: fecha(v('fecha')) || fechaPorDefecto,
        reparto: String(v('reparto') == null ? '' : v('reparto')).trim() || repartoDesdeExcel(establecimiento, nombre, menu, num(v('cupo'))) || '',
        establecimiento: establecimiento,
        menu: String(v('menu') == null ? '' : v('menu')).trim(),
        cupo: num(v('cupo')),
        producto: producto,
        unidad: String(v('unidad') == null ? '' : v('unidad')).trim(),
        cantidad: cant,
        extra: String(v('extra') == null ? '' : v('extra')).trim(),
        hoja: f._hoja || nombre
      });
    }
    if (!out.length) { throw new Error('El archivo de Odoo no tiene filas válidas (' + nombre + ').'); }
    return out;
  }

  // ---------- Odoo: PDF (usa el extractor del comparador anterior) ----------
  async function filasPdf(buffer, nombre, fechaPorDefecto) {
    if (!LEGADO || !LEGADO.abrirPdf) { throw new Error('Falta el módulo de lectura de PDF.'); }
    var pdf = await LEGADO.abrirPdf(buffer);
    var paginas = await pdf.paginas(function () { });
    var out = [];
    paginas.forEach(function (p) {
      var nota = LEGADO.notaDesdePagina(p);
      if (!nota) { return; }
      var items = p.Items || [];
      var extra = '';
      for (var i = 0; i < items.length; i++) {
        if (/^(EXTRA|OBSERVACION|OBSERVACIONES|OBS)\b/i.test(items[i].Text || '')) {
          extra = String(items[i].Text || '').replace(/^[^:]*:\s*/, '').trim();
          if (items[i + 1]) { extra = (extra + ' ' + items[i + 1].Text).trim(); }
          break;
        }
      }
      var productos = (nota.G1 || []).concat(nota.G2 || []);
      productos.forEach(function (it) {
        var cant = num(it.Cantidad);
        if (cant == null || !it.Producto) { return; }
        out.push({
          fecha: nota.FechaCanonica || fechaPorDefecto,
          reparto: nota.Ruta || '',
          establecimiento: nota.Escuela || '',
          menu: nota.Tipo || nota.Etiqueta || '',
          cupo: nota.CuposTipo != null ? nota.CuposTipo : nota.CuposDMC,
          producto: it.Producto,
          unidad: it.Unidad || '',
          cantidad: cant,
          extra: extra,
          hoja: 'pág. ' + p.Page
        });
      });
    });
    if (!out.length) { throw new Error('No se pudieron leer productos del PDF de Odoo (' + nombre + ').'); }
    return out;
  }

  // ---------- Odoo PDF "Lista de Productos" (grilla por Ola) ----------
  // A diferencia del PDF de remitos, aca cada pagina es una matriz:
  // establecimientos en filas y productos en columnas. Se reconstruye
  // usando la posicion X de cada fragmento de texto.
  function lineasDeRuns(runs) {
    var orden = runs.filter(function (r) { return !r.White && String(r.Text || '') !== ''; })
      .sort(function (a, b) { return a.Y - b.Y; });
    var grupos = [];
    orden.forEach(function (r) {
      for (var i = grupos.length - 1; i >= 0; i--) {
        if (Math.abs(grupos[i].Y - r.Y) <= 2.5) { grupos[i].Runs.push(r); return; }
        if (grupos[i].Y < r.Y - 2.5) { break; }
      }
      grupos.push({ Y: r.Y, Runs: [r] });
    });
    grupos.forEach(function (g) {
      g.Runs.sort(function (a, b) { return a.X - b.X; });
      // el PDF escribe cada letra como un fragmento distinto: se reconstruyen
      // palabras midiendo el espacio entre fragmentos.
      var celdas = [], actual = null;
      g.Runs.forEach(function (r) {
        var t = String(r.Text || '');
        if (!t.trim()) { actual = null; return; }
        var size = r.Size || 10;
        if (actual && r.X - actual.fin <= 0.8 * size) {
          actual.texto += t;
          actual.fin = r.X + 0.5 * size * t.length;
        } else {
          actual = { X: r.X, texto: t, fin: r.X + 0.5 * size * t.length };
          celdas.push(actual);
        }
      });
      g.Celdas = celdas.map(function (c) {
        return { X: c.X, Texto: c.texto.replace(/\s+/g, ' ').trim() };
      });
      g.Texto = g.Celdas.map(function (c) { return c.Texto; }).join(' ').replace(/\s+/g, ' ').trim();
    });
    // en este PDF la Y es negativa: -28 esta arriba y -970 abajo
    return grupos.sort(function (a, b) { return b.Y - a.Y; });
  }
  function celdaFrase(linea, frase) {
    var palabras = norm(frase).split(' ').filter(Boolean);
    var cs = linea.Celdas || [];
    for (var i = 0; i < cs.length; i++) {
      var j = i, k = 0;
      while (j < cs.length && k < palabras.length && norm(cs[j].Texto) === palabras[k]) { j++; k++; }
      if (k === palabras.length) { return cs[i]; }
    }
    return null;
  }
  function textoEnRango(linea, ini, fin) {
    return (linea.Celdas || []).filter(function (c) { return c.X >= ini && c.X < fin; })
      .map(function (c) { return c.Texto; }).join(' ').replace(/\s+/g, ' ').trim();
  }
  function columnaDe(x, columnas) {
    // Los valores estan alineados a la derecha: se asigna a la columna
    // cuyo encabezado sea el ultimo que no supera la posicion del valor.
    // Margen 24: numeros largos como "9,900.00" (HUEVO x gr) empiezan hasta
    // 20 px a la izquierda de su cabecera; con 12 caian en EMPANADAS POLLO.
    var mejor = -1;
    for (var i = 0; i < columnas.length; i++) {
      if (columnas[i].x <= x + 24) { mejor = i; } else { break; }
    }
    if (mejor < 0 && columnas.length) { mejor = 0; }
    return mejor;
  }
  function columnaDeEncabezado(x, columnas) {
    // los nombres de producto estan centrados bajo la unidad: se usa la
    // distancia absoluta, no la alineacion a derecha de los valores.
    var mejor = -1, dist = Infinity;
    for (var i = 0; i < columnas.length; i++) {
      var d = Math.abs(x - columnas[i].x);
      if (d < dist) { dist = d; mejor = i; }
    }
    return dist <= 70 ? mejor : -1;
  }
  function nombreColumna(partes) {
    partes.sort(function (a, b) { return (b.y - a.y) || (a.x - b.x); });
    return partes.map(function (p) { return String(p.t || '').trim(); })
      .filter(Boolean).join(' ').replace(/\s+/g, ' ').trim();
  }

  // En el Excel cada colegio pertenece a un solo reparto (verificado: 203
  // establecimientos, ninguno repetido). Se usa como respaldo cuando una página
  // del PDF no trae el encabezado "Ola:" y el parser arrastraría el reparto
  // anterior. Ej.: E.E.S 4 -> R1, pero SAM 4 - La Hora Feliz -> R SAM 1.
  var mapaRepartoExcel = null;
  var setEstRepExcel = null;
  // El Excel escribe "E.E.S 4" y el PDF "ES 4": se unifican las formas del
  // nombre del colegio, pero sin confundir "SAM 4" con "E.E.S 4".
  var ALIAS_EST = {
    'JI MUNDO FELIZ': 'JI-MUNDO-FELIZ',
    'JARDIN MUNDO FELIZ': 'JI-MUNDO-FELIZ',
    'JARDIN DE INFANTES MUNDO FELIZ': 'JI-MUNDO-FELIZ',
    'JI MUNDO': 'JI-MUNDO-FELIZ',
    'JARDIN MUNDO': 'JI-MUNDO-FELIZ',
    // SAM / establecimientos con nombres distintos en Excel y Odoo.
    'SAM 1 HOGAR Y REFUGIO DE MUJERES': 'SAM-HOGAR-REFUGIO-MUJERES',
    'HOGAR Y REFUGIO DE MUJERES': 'SAM-HOGAR-REFUGIO-MUJERES',
    'SAM 16 CASA DON ORIONE EX HOGAR CASA DEL NINO': 'SAM-CASA-DON-ORIONE',
    'CASA DON ORIONE EX HOGAR CASA DEL NINO': 'SAM-CASA-DON-ORIONE',
    'SAM 16 CASA DON ORIONE EX HOGAR CASA': 'SAM-CASA-DON-ORIONE',
    'CASA DON ORIONE EX HOGAR CASA': 'SAM-CASA-DON-ORIONE',
    'SAM 15 COMEDOR ESPERANZA': 'SAM-COMEDOR-ESPERANZA',
    'COMEDOR ESPERANZA': 'SAM-COMEDOR-ESPERANZA',
    'SAM 21 ESPACIO OPERATIVO SOLIDARIO': 'SAM-ESPACIO-OPERATIVO-SOLIDARIO',
    'ESPACIO OPERATIVO SOLIDARIO': 'SAM-ESPACIO-OPERATIVO-SOLIDARIO',
    'SAM 2 HOGAR DE DIA MUNICIPAL': 'SAM-HOGAR-DIA-MUNICIPAL',
    'HOGAR DE DIA MUNICIPAL': 'SAM-HOGAR-DIA-MUNICIPAL',
    'SAM 3 LOS CHAQUENITOS': 'SAM-LOS-CHAQUENITOS',
    'LOS CHAQUENITOS': 'SAM-LOS-CHAQUENITOS',
    'SAM 22 NUEVO COMIENZO': 'SAM-NUEVO-COMIENZO',
    'NUEVO COMIENZO': 'SAM-NUEVO-COMIENZO',
    'SAM 10 AGRUPACION AGUSTIN TOSCO 3 DE FEBRERO': 'SAM-AGUSTIN-TOSCO-3-FEBRERO',
    'AGRUPACION AGUSTIN TOSCO 3 DE FEBRERO': 'SAM-AGUSTIN-TOSCO-3-FEBRERO',
    'SAM 12 MERENDERO INDIRA': 'SAM-MERENDERO-INDIRA',
    'MERENDERO INDIRA': 'SAM-MERENDERO-INDIRA',
    'SAM 13 NUEVA VIDA': 'SAM-NUEVA-VIDA',
    'NUEVA VIDA': 'SAM-NUEVA-VIDA',
    'SAM 8 MOV NUESTRA AMERICA GRACIELA DOMINGUEZ': 'SAM-MOV-NUESTRA-AMERICA-GRACIELA-DOMINGUEZ',
    'MOV NUESTRA AMERICA GRACIELA DOMINGUEZ': 'SAM-MOV-NUESTRA-AMERICA-GRACIELA-DOMINGUEZ',
    'SAM 6 ESPACIO CARLOS ALMIRON': 'SAM-ESPACIO-CARLOS-ALMIRON',
    'ESPACIO CARLOS ALMIRON': 'SAM-ESPACIO-CARLOS-ALMIRON',
    'SAM 7 AGRUPACION WALTER TOSCO EL TALA': 'SAM-WALTER-TOSCO-EL-TALA',
    'AGRUPACION WALTER TOSCO EL TALA': 'SAM-WALTER-TOSCO-EL-TALA',
    'SAM 19 ESPACIO MICAELA GARCIA': 'SAM-ESPACIO-MICAELA-GARCIA',
    'ESPACIO MICAELA GARCIA': 'SAM-ESPACIO-MICAELA-GARCIA',
    'SAM 4 U B P VILLA TALLERES': 'SAM-UBP-VILLA-TALLERES',
    'UBP VILLA TALLERES': 'SAM-UBP-VILLA-TALLERES',
    'SAM 17 10 DE NOVIEMBRE': 'SAM-10-NOVIEMBRE',
    '10 DE NOVIEMBRE': 'SAM-10-NOVIEMBRE',
    'SAM 18 NUESTRA AMERICA LOS PIBES DE LA 5TA': 'SAM-LOS-PIBES-5TA',
    'NUESTRA AMERICA LOS PIBES DE LA 5TA': 'SAM-LOS-PIBES-5TA',
    'SAM 11 AGRUPACION AGUSTIN TOSCO WALTER CORIA': 'SAM-AGUSTIN-TOSCO-WALTER-CORIA',
    'AGRUPACION AGUSTIN TOSCO WALTER CORIA': 'SAM-AGUSTIN-TOSCO-WALTER-CORIA',
    'SAM 20 ESPERANZA': 'SAM-ESPERANZA-20',
    'ESPERANZA': 'SAM-ESPERANZA-20',
    'SAM 5 LOS LAUCHITAS': 'SAM-LOS-LAUCHITAS',
    'LOS LAUCHITAS': 'SAM-LOS-LAUCHITAS',
    'SAM 14 UNE VIDAS': 'SAM-UNE-VIDAS',
    'UNE VIDAS': 'SAM-UNE-VIDAS',
    // R19 / jardines
    'CRECIENDO JUNTOS MATERNAL': 'CRECIENDO-JUNTOS-MATERNAL',
    'MATERNAL CRECIENDO JUNTOS': 'CRECIENDO-JUNTOS-MATERNAL',
    // R13
    'PRIMARIA 11': 'PRI-11', 'EP 11': 'PRI-11', 'E P 11': 'PRI-11', 'E.P. 11': 'PRI-11',
    'PRIMARIA 14': 'PRI-14', 'EP 14': 'PRI-14', 'E P 14': 'PRI-14', 'E.P. 14': 'PRI-14',
    'PRIMARIA 19': 'PRI-19', 'EP 19': 'PRI-19', 'E P 19': 'PRI-19', 'E.P. 19': 'PRI-19',
    'PRIMARIA 29': 'PRI-29', 'EP 29': 'PRI-29', 'E P 29': 'PRI-29', 'E.P. 29': 'PRI-29',
    'PRIMARIA 69': 'PRI-69', 'EP 69': 'PRI-69', 'E P 69': 'PRI-69', 'E.P. 69': 'PRI-69',
    'SECUNDARIA 16 ANEXO': 'SEC-16-ANEXO', 'ES 16 ANEXO': 'SEC-16-ANEXO', 'ES16 ANEXO': 'SEC-16-ANEXO', 'E.S. 16 ANEXO': 'SEC-16-ANEXO', 'EES 16 ANEXO': 'SEC-16-ANEXO',
    'SECUNDARIA 4': 'SEC-4', 'ES 4': 'SEC-4', 'E.S. 4': 'SEC-4', 'EES 4': 'SEC-4', 'E.E.S. 4': 'SEC-4',
    'SECUNDARIA 47': 'SEC-47', 'ES 47': 'SEC-47', 'E.S. 47': 'SEC-47', 'EES 47': 'SEC-47',
    'SECUNDARIA 48': 'SEC-48', 'ES 48': 'SEC-48', 'E.S. 48': 'SEC-48', 'EES 48': 'SEC-48',
    'SECUNDARIA 58': 'SEC-58', 'ES 58': 'SEC-58', 'E.S. 58': 'SEC-58', 'EES 58': 'SEC-58',
    // R16
    'PRIMARIA 16': 'PRI-16', 'EP 16': 'PRI-16', 'E P 16': 'PRI-16', 'E.P. 16': 'PRI-16',
    'PRIMARIA 31': 'PRI-31', 'EP 31': 'PRI-31', 'E P 31': 'PRI-31', 'E.P. 31': 'PRI-31',
    'PRIMARIA 40': 'PRI-40', 'EP 40': 'PRI-40', 'E P 40': 'PRI-40', 'E.P. 40': 'PRI-40',
    'PRIMARIA 43': 'PRI-43', 'EP 43': 'PRI-43', 'E P 43': 'PRI-43', 'E.P. 43': 'PRI-43',
    'PRIMARIA 44': 'PRI-44', 'EP 44': 'PRI-44', 'E P 44': 'PRI-44', 'E.P. 44': 'PRI-44',
    'PRIMARIA 45': 'PRI-45', 'EP 45': 'PRI-45', 'E P 45': 'PRI-45', 'E.P. 45': 'PRI-45',
    'PRIMARIA 74': 'PRI-74', 'EP 74': 'PRI-74', 'E P 74': 'PRI-74', 'E.P. 74': 'PRI-74',
    'SECUNDARIA 39': 'SEC-39', 'ES 39': 'SEC-39', 'E.S. 39': 'SEC-39', 'EES 39': 'SEC-39',
    'SECUNDARIA 44': 'SEC-44', 'ES 44': 'SEC-44', 'E.S. 44': 'SEC-44', 'EES 44': 'SEC-44'
  };
  function claveColegio(v) {
    var n0 = norm(v);
    if (ALIAS_EST[n0]) { return ALIAS_EST[n0]; }
    var base = baseColegio(v);
    if (base && ALIAS_EST[base]) { return ALIAS_EST[base]; }
    var s = n0.replace(/[^A-Z0-9]/g, '');
    s = s.replace(/^EESB|^ESB/, 'ES').replace(/^EES/, 'ES').replace(/^EEP/, 'EP')
      .replace(/^SECUNDARIA/, 'SEC').replace(/^PRIMARIA/, 'PRI').replace(/^TECNICA/, 'TEC');
    var m = /^(ES|EPB|EPI|EP|SAM|JI|CEC|CDI|SEC|PRI|TEC|JARDINDEINFANTES|JARDIN)(\d+)/.exec(s);
    if (m) {
      var pref = m[1], num = m[2];
      if (pref === 'JARDIN' || pref === 'JARDINDEINFANTES') { pref = 'JI'; }
      if (pref === 'EPB' || pref === 'EPI' || pref === 'EP' || pref === 'PRI') { pref = 'PRI'; }
      if (pref === 'ES' || pref === 'SEC') { pref = 'SEC'; }
      return pref + '-' + num;
    }
    var d = s.match(/\d+/);
    return d ? d[0] : s;
  }
  // "SAM 25 - Esperanza" (Excel) y "Comedor Esperanza" (PDF) deben caer en el
  // mismo reparto. Se compara también el nombre base, sin prefijos ni números.
  // El filtro de establecimiento debe entender las mismas nomenclaturas:
  // "ES 4", "E.E.S 4" y "EES 4" son el mismo colegio.
  function filtroEstKey(v) {
    var s = norm(v).replace(/[.\s]/g, '').toUpperCase();
    return s.replace(/^EESB|^ESB/, 'ES').replace(/^EES/, 'ES').replace(/^EEP/, 'EPB').replace(/^EPB/, 'EP')
      .replace(/^SECUNDARIA/, 'SEC').replace(/^PRIMARIA/, 'PRI').replace(/^TECNICA/, 'TEC');
  }
  // El filtro por establecimiento también respeta los alias: buscar
  // "Jardin Mundo Feliz" debe mostrar las filas que Odoo llama "JI MUNDO".
  function coincideFiltroEst(v, filtro) {
    if (filtroEstKey(v).indexOf(filtroEstKey(filtro)) >= 0) { return true; }
    var k = claveColegio(v), kf = claveColegio(filtro);
    return !!(k && kf && k === kf);
  }
  function baseColegio(v) {
    var s = norm(v).replace(/\b(COMEDOR|COLEGIO|ESCUELA|JARDIN DE INFANTES|JARDIN|SAM|SECUNDARIA|PRIMARIA|TECNICA|EESB|ESB|EES|EEP|EPI|EPB|EP|ES|JI|CEC|CDI|TEC|SEC|PRI)\b/g, ' ');
    s = s.replace(/\d+/g, ' ').replace(/\s+/g, ' ').trim();
    return /[A-Z]/.test(s) ? s : '';
  }
  function repartoDesdeNombreArchivo(nombre) {
    var s = String(nombre || '');
    var m = /\bR\s*SAM\s*(\d+)\b/i.exec(s) || /\bSAM\s*(\d+)\b/i.exec(s);
    if (m) { return 'R SAM ' + m[1]; }
    m = /\bR\s*(\d+)\b/i.exec(s);
    if (m) { return 'R' + m[1]; }
    return '';
  }
  var candidatosRepartoExcel = null;
  function tokKey(v) {
    var t = norm(v).split(' ').filter(function (x) { return x && !/^\d+$/.test(x); });
    t.sort();
    return t.join(' ');
  }
  function clavesEst(v) {
    return [norm(v), claveColegio(v), baseColegio(v), tokKey(v)].filter(Boolean);
  }
  function construirMapaRepartoExcel() {
    if (mapaRepartoExcel) { return; }
    mapaRepartoExcel = {};
    setEstRepExcel = {};
    candidatosRepartoExcel = {};
    var dudoso = {};
    (DATOS && DATOS.planillas || []).forEach(function (p) {
      (p.filas || []).forEach(function (f) {
        var e = String(f.establecimiento || '').trim();
        if (!e || !p.reparto) { return; }
        var rk = repartoKey(p.reparto);
        var cand = { reparto: p.reparto, menu: String(f.menu_corto || f.menu || '').trim(), cupo: f.cupo };
        clavesEst(e).forEach(function (k) {
          setEstRepExcel[k + '|' + rk] = p.reparto;
          (candidatosRepartoExcel[k] = candidatosRepartoExcel[k] || []).push(cand);
        });
        var claveMapa = norm(e), k = claveColegio(e), base = baseColegio(e);
        mapaRepartoExcel[claveMapa] = p.reparto;
        [[k, p.reparto], [base, p.reparto]].forEach(function (par) {
          if (!par[0]) { return; }
          if (!mapaRepartoExcel[par[0]]) { mapaRepartoExcel[par[0]] = par[1]; }
          else if (mapaRepartoExcel[par[0]] !== par[1]) { dudoso[par[0]] = true; }
        });
      });
    });
    Object.keys(dudoso).forEach(function (k) { delete mapaRepartoExcel[k]; });
  }
  function repartoDesdeExcel(establecimiento, nombreArchivo, menu, cupo) {
    var porArchivo = repartoDesdeNombreArchivo(nombreArchivo);
    construirMapaRepartoExcel();
    var e2 = String(establecimiento || '').trim();
    var claves = clavesEst(e2);
    var menuN = norm(menu || '');
    var cupoN = cupo == null || cupo === '' ? null : Number(cupo);
    var cands = [];
    claves.forEach(function (k) { (candidatosRepartoExcel[k] || []).forEach(function (c) { cands.push(c); }); });
    function confirmado(c) {
      var rk = repartoKey(c.reparto);
      return claves.some(function (k) { return !!setEstRepExcel[k + '|' + rk]; });
    }
    function score(c) {
      var pts = 0;
      if (menuN && c.menu) {
        if (menuEquivalente(menu, c.menu)) { pts += 8; }
        else if (norm(c.menu).indexOf(menuN) >= 0 || menuN.indexOf(norm(c.menu)) >= 0) { pts += 4; }
      }
      if (cupoN != null && c.cupo != null && cantIgual(cupoN, c.cupo)) { pts += 3; }
      return pts;
    }
    // Si el Excel confirma este establecimiento en un reparto, usarlo.
    // Esto evita que un archivo con nombre R9 meta establecimientos que en
    // Excel pertenecen a R19 (u otro reparto) por coincidencia de nombre.
    var mejorConf = '', mejorConfPts = -1;
    cands.forEach(function (c) {
      if (!confirmado(c)) { return; }
      var pts = score(c);
      if (pts > mejorConfPts) { mejorConfPts = pts; mejorConf = c.reparto; }
    });
    if (mejorConf) { return mejorConf; }
    if (porArchivo) { return porArchivo; }
    var directo = mapaRepartoExcel[norm(e2)] || mapaRepartoExcel[claveColegio(e2)] ||
      mapaRepartoExcel[baseColegio(e2)] || '';
    if (directo) { return directo; }
    var mejor = '', mejorPts = -1;
    cands.forEach(function (c) {
      var pts = score(c);
      if (pts > mejorPts) { mejorPts = pts; mejor = c.reparto; }
    });
    return mejorPts > 0 ? mejor : '';
  }
  function repartoConfirmadoPorExcel(establecimiento, reparto) {
    var rk = repartoKey(reparto);
    if (!rk) { return false; }
    construirMapaRepartoExcel();
    return clavesEst(establecimiento).some(function (k) { return !!setEstRepExcel[k + '|' + rk]; });
  }

  async function filasPdfPlanillas(buffer, nombre, fechaPorDefecto) {
    if (!LEGADO || !LEGADO.abrirPdf) { throw new Error('Falta el módulo de lectura de PDF.'); }
    var pdf = await LEGADO.abrirPdf(buffer);
    var paginas = await pdf.celdas(function () { });
    var esLista = paginas.some(function (p) {
      return lineasDeRuns(p.Runs).some(function (l) { return l.Texto.indexOf('Lista de Materiales') >= 0; });
    });
    if (!esLista) { throw new Error('NO_ES_LISTA_DE_PRODUCTOS'); }

    var out = [], ola = '', municipio = '', fechaDoc = fechaPorDefecto || '', ultima = null;
    var ultCols = null, ultXMat = 0, ultXObs = 0, ultXEst = 0, ultXCup = 0, ultFinMat = 0, ultFinCupo = 0, ultTieneObs = false;

    // La fecha de la planilla es la del WAVE, NO la de impresión. En algunos
    // renglones el día queda en una línea aparte ("WAVE 2026-11-" y luego "11"),
    // así que se completa con una línea vecina antes de aceptarla.
    function fechaOla(lineas, idx, texto) {
      var m = /\bWAVE\s+(\d{4}-\d{2}-\d{2})/.exec(texto);
      if (m) { return m[1]; }
      for (var q = idx + 1; q < lineas.length && q <= idx + 3; q++) {
        var mv = /\bWAVE\s+(\d{4}-\d{2}-\d{2})/.exec(lineas[q].Texto);
        if (mv) { return mv[1]; }
      }
      var p = /\bWAVE\s+(\d{4}-\d{2}-\d{0,2})-?\s*$/.exec(texto);
      if (!p) { return ''; }
      var base = p[1], dias = [], j, k, d;
      for (j = idx - 1; j >= 0 && j >= idx - 3; j--) {
        d = /^(\d{1,2})$/.exec(lineas[j].Texto); if (d) { dias.push(d[1]); }
      }
      for (k = idx + 1; k < lineas.length && k <= idx + 3; k++) {
        d = /^(\d{1,2})$/.exec(lineas[k].Texto); if (d) { dias.push(d[1]); }
      }
      var partes = base.split('-');
      if (partes.length === 2 && dias.length) { base += '-' + ('0' + dias[0]).slice(-2); }
      else if (partes.length === 3 && partes[2].length === 1) {
        base = partes[0] + '-' + partes[1] + '-' + ('0' + partes[2]);
      }
      return /^\d{4}-\d{2}-\d{2}$/.test(base) ? base : '';
    }
    var preparadas = paginas.map(function (pag) {
      var lineas = lineasDeRuns(pag.Runs), info = { ola: '', municipio: '', wave: '' };
      lineas.forEach(function (l, i) {
        var m = /^Ola\s*:?\s*(.*)$/i.exec(l.Texto);
        if (!m) { return; }
        var valor = m[1].trim(), idx = i, sig;
        // En varias páginas el PDF parte el encabezado: "Ola:" queda solo y
        // "R1 - MUNICIPALIDAD ... - WAVE ..." en la línea siguiente. Seguimos
        // juntando líneas hasta tener reparto, municipio y WAVE.
        while ((!/MUNICIP/i.test(valor) || !/\bWAVE\b/i.test(valor)) &&
               idx - i < 3 && idx + 1 < lineas.length) {
          sig = lineas[idx + 1].Texto.trim();
          if (!sig || /^Ola\s*:/i.test(sig)) { break; }
          idx++;
          valor = (valor + ' ' + sig).trim();
        }
        if (!valor || (!/MUNICIP/i.test(valor) && !/\bWAVE\b/i.test(valor))) { return; }
        var partes = valor.split(/\s+-\s+/).map(function (x) {
          return String(x || '').replace(/\s*-\s*$/, '').trim();
        });
        info.ola = partes[0] || '';
        var mun = partes.filter(function (x) { return /^MUNICIP/i.test(x); })[0];
        info.municipio = mun || '';
        info.wave = fechaOla(lineas, idx, valor);
      });
      return { lineas: lineas, info: info };
    });
    // La fecha de impresión sólo se usa si el PDF no trae ningún WAVE.
    var fechaImpresion = '';
    preparadas.forEach(function (pp) {
      pp.lineas.forEach(function (l) {
        var mf = /\bFecha:\s*(\d{1,2}\/\d{1,2}\/\d{4})/.exec(l.Texto);
        if (mf && !fechaImpresion) { fechaImpresion = fecha(mf[1]); }
      });
    });
    if (!fechaDoc) { fechaDoc = fechaImpresion; }

    paginas.forEach(function (pag, pi) {
      var lineas = preparadas[pi].lineas, info = preparadas[pi].info;
      ultima = null;
      if (info.ola) { ola = info.ola; municipio = info.municipio; }
      if (info.wave) { fechaDoc = info.wave; }

      var idxCab = -1;
      for (var li = 0; li < lineas.length; li++) {
        var tx = lineas[li].Texto;
        var tx2 = tx + ' ' + (lineas[li + 1] ? lineas[li + 1].Texto : '');
        if ((tx.indexOf('Lista de Materiales') >= 0 || tx.indexOf('Lista de materiales') >= 0) &&
            tx.indexOf('Establecimiento') >= 0 && tx.indexOf('Cupo') >= 0) {
          idxCab = li; break;
        }
        if ((tx2.indexOf('Lista de Materiales') >= 0 || tx2.indexOf('Lista de materiales') >= 0) &&
            tx2.indexOf('Establecimiento') >= 0 && tx2.indexOf('Cupo') >= 0) {
          idxCab = li; break;
        }
      }
      var xMat, xObs, xEst, xCup, columnas, finMat, finCupo, rObs;
      if (idxCab >= 0) {
        var cab = lineas[idxCab];
        var cab2 = lineas[idxCab + 1] ? { Celdas: cab.Celdas.concat(lineas[idxCab + 1].Celdas), Texto: cab.Texto + ' ' + lineas[idxCab + 1].Texto, X: cab.X, Y: cab.Y } : cab;
        var rMat = celdaFrase(cab, 'Lista de Materiales') || celdaFrase(cab2, 'Lista de Materiales');
        rObs = celdaFrase(cab, 'Observación') || celdaFrase(cab, 'Observacion') || celdaFrase(cab2, 'Observación') || celdaFrase(cab2, 'Observacion');
        var rEst = celdaFrase(cab, 'Establecimiento') || celdaFrase(cab2, 'Establecimiento');
        var rCup = celdaFrase(cab, 'Cupo') || celdaFrase(cab2, 'Cupo');
        if (!rMat || !rEst || !rCup) { return; }
        if (celdaFrase(cab2, 'Lista de Materiales') || celdaFrase(cab2, 'Establecimiento') || celdaFrase(cab2, 'Cupo')) { cab = cab2; }
        xMat = rMat.X; xObs = rObs ? rObs.X : xMat + 100; xEst = rEst.X; xCup = rCup.X;

        columnas = cab.Celdas.filter(function (r) { return r.X > xCup + 15; })
          .sort(function (a, b) { return a.X - b.X; })
          .map(function (r) {
            return { x: r.X, unidad: String(r.Texto || '').trim(), partes: [], nombre: '' };
          });
        if (!columnas.length) { return; }
        columnas.forEach(function (c) { if (c.unidad === '-') { c.esExtra = true; } });

        finMat = rObs ? xObs - 8 : xEst - 8;
        finCupo = columnas.length ? (xCup + columnas[0].x) / 2 : xCup + 60;
        function esFilaDatos(ln) {
          if (/TOTAL GENERAL|Página|administracion@/i.test(ln.Texto)) { return false; }
          var m = textoEnRango(ln, xMat - 8, finMat);
          var c = textoEnRango(ln, xCup - 8, finCupo);
          return m && num(c) != null;
        }
        var idxDatos = lineas.length;
        for (var bi = idxCab + 1; bi < lineas.length; bi++) {
          if (esFilaDatos(lineas[bi])) { idxDatos = bi; break; }
        }
        for (var ni = idxCab + 1; ni < idxDatos; ni++) {
          var ln = lineas[ni];
          if (/TOTAL GENERAL|Página|administracion@/i.test(ln.Texto)) { continue; }
          ln.Celdas.forEach(function (r) {
            if (r.X <= xCup + 10) { return; }
            var t = String(r.Texto || '').trim();
            if (!t || t === '-') { return; }
            var ci = norm(t) === 'EXTRA' ? columnas.length - 1 : columnaDeEncabezado(r.X, columnas);
            if (ci >= 0) { columnas[ci].partes.push({ y: ln.Y, t: t, x: r.X }); }
          });
        }
        columnas.forEach(function (c) { c.nombre = nombreColumna(c.partes); });
        ultCols = columnas.map(function (c) { return { x: c.x, unidad: c.unidad, nombre: c.nombre, esExtra: !!c.esExtra }; });
        ultXMat = xMat; ultXObs = xObs; ultXEst = xEst; ultXCup = xCup; ultFinMat = finMat; ultFinCupo = finCupo; ultTieneObs = !!rObs;
      } else if (ultCols && ultCols.length) {
        // Página continuación sin encabezado (p.ej. pág 2/2): reutilizar columnas anteriores.
        xMat = ultXMat; xObs = ultXObs; xEst = ultXEst; xCup = ultXCup; finMat = ultFinMat; finCupo = ultFinCupo; rObs = ultTieneObs ? { X: ultXObs } : null;
        columnas = ultCols.map(function (c) { return { x: c.x, unidad: c.unidad, nombre: c.nombre, esExtra: !!c.esExtra, partes: [] }; });
        function esFilaDatos(ln) {
          if (/TOTAL GENERAL|Página|administracion@|Lista de Materiales|Establecimiento/i.test(ln.Texto)) { return false; }
          var m = textoEnRango(ln, xMat - 8, finMat);
          var c = textoEnRango(ln, xCup - 8, finCupo);
          return m && num(c) != null;
        }
        var idxDatos = lineas.length;
        for (var bi2 = 0; bi2 < lineas.length; bi2++) {
          if (esFilaDatos(lineas[bi2])) { idxDatos = bi2; break; }
        }
      } else {
        return;
      }

      // filas de datos
      var diStart = (typeof idxDatos !== 'undefined') ? idxDatos : (idxCab >= 0 ? idxCab + 1 : 0);
      for (var di = diStart; di < lineas.length; di++) {
        var l = lineas[di];
        if (/TOTAL GENERAL|Página|administracion@/i.test(l.Texto)) { continue; }
        var materia = textoEnRango(l, xMat - 8, finMat);
        var observa = rObs ? textoEnRango(l, xObs - 8, xEst - 8) : '';
        var estable = textoEnRango(l, xEst - 8, xCup - 8);
        var cupoTxt = textoEnRango(l, xCup - 8, finCupo);
        // El PDF manda: si la página trae "Ola:", ese es el reparto real de la
        // fila. El Excel sólo se usa como respaldo cuando la página no trae
        // Ola (y entonces se compara el colegio, con nombre base).
        // Antes el Excel ganaba siempre y una "ES 4" del reparto R13 (pág. 32)
        // se metía en R1, donde aparecía un TÉ NORY que el R1 no tiene.
        // "SAM1" se normaliza a SAM-1, nunca a R1 (ver repartoKey).
        var repartoFila = info.ola || repartoDesdeExcel(estable, nombre, materia, num(cupoTxt)) || ola;
        if (!materia || !estable || num(cupoTxt) == null) {
          // Continuacion de una fila: el PDF parte el texto en dos lineas.
          // En "Lista de Productos" también parte el establecimiento:
          //   "Jardín Rincón" / "Feliz N°8"
          // Si sólo se unía el menú, se perdía el número del jardín y todos
          // quedaban como "Jardín Rincón" (la diferencia está en el N°).
          if (ultima && num(cupoTxt) == null) {
            if (materia) {
              if (ultima.material.indexOf(materia) < 0) { ultima.material += ' ' + materia; }
              if (ultima.menu.indexOf(materia) < 0) { ultima.menu += ' ' + materia; }
            }
            if (estable && ultima.establecimiento.indexOf(estable) < 0) {
              ultima.establecimiento += ' ' + estable;
            }
          }
          continue;
        }
        var fila = {
          reparto: repartoFila,
          reparto_num: (String(repartoFila).match(/\d+/) || [])[0] || '',
          reparto_del_pdf: info.ola || '',
          municipio: municipio,
          fecha: fechaDoc,
          establecimiento: estable,
          // En este PDF la columna "Lista de Materiales" es el menú del Excel.
          // "Observación" se guarda aparte (no reemplaza al menú).
          menu: materia,
          observacion: observa,
          material: materia,
          cupo: num(cupoTxt),
          hoja: 'pág. ' + pag.Page,
          columnas: []
        };
        var vistos = {};
        l.Celdas.forEach(function (r) {
          if (r.X < finCupo) { return; }
          var t = String(r.Texto || '').trim();
          if (!t || t === '-' || /^\(/.test(t)) { return; }
          var eqm = /\(([\d.,\s]+)\)/.exec(t);
          var cantidadEq = eqm ? num(eqm[1]) : null;
          var v = num(t.replace(/\s*\([^)]*\)/g, ''));
          var ci = columnaDe(r.X, columnas);
          if (ci < 0 || vistos[ci]) { return; }
          vistos[ci] = true;
          var c = columnas[ci];
          var productoNombre = c.nombre || (c.esExtra ? 'Extra' : 'Producto ' + (ci + 1));
          var extraFlag = c.esExtra;
          if (v == null && c.esExtra) {
            var mExtra = /^\s*(.+?)\s*:\s*([\d.,]+)\s*$/.exec(t);
            if (!mExtra) { mExtra = /^\s*(.+?)\s+([\d.,]+)\s*$/.exec(t); }
            if (mExtra) {
              productoNombre = mExtra[1].trim();
              v = num(mExtra[2]);
              extraFlag = false;
            } else if (fila && fila.cupo != null && /[A-ZÁÉÍÓÚÑ]/i.test(t) && !/^(SI|NO|OK|X|-)$/.test(String(t).trim().toUpperCase())) {
              // Texto sin cantidad (ej. "VIANDA SIN TACC"): usar cupo como cantidad.
              productoNombre = String(t).trim();
              v = Number(fila.cupo);
              extraFlag = false;
            } else { return; }
          }
          if (v == null) { return; }
          fila.columnas.push({
            producto: productoNombre + (c.unidad && c.unidad !== '-' ? ' (' + c.unidad + ')' : ''),
            columna: c.nombre,
            unidad: c.unidad === '-' ? '' : c.unidad,
            cantidad: v,
            cantidadEq: cantidadEq,
            extra: extraFlag
          });
        });
        if (fila.columnas.length) { out.push(fila); ultima = fila; }
      }
    });
    if (!out.length) { throw new Error('No se pudieron leer filas del PDF de Odoo (' + nombre + ').'); }
    return out;
  }
  function aplanarGrillaPdf(grilla) {
    var out = [];
    grilla.forEach(function (f) {
      (f.columnas || []).forEach(function (c) {
        // En el PDF la unidad es la presentacion (1KG, 300G, Unidades...).
        var unidadPdfN = norm(c.unidad || '');
        // Odoo directo trae el nombre completo del producto (en el PDF sale cortado con "...").
        var nombreFull = c.producto_completo || c.columna || c.producto || '';
        var nombreN = norm(nombreFull);
        var unidad = 'UN';
        var cantidad = c.cantidad;
        var cantidadEq = c.cantidadEq;
        if (/(?:^|[^A-Z])KG(?![A-Z])/.test(nombreN) || /(?:^| )KG(?:$| )/.test(unidadPdfN) || /^1KG$/.test(unidadPdfN.replace(/ /g,''))) {
          unidad = 'KG';
        } else if (/^(G|GR|GRS|GRAMOS)$/.test(unidadPdfN.replace(/ /g,''))) {
          unidad = 'KG';
          cantidad = cantidad / 1000;
          if (cantidadEq != null) { cantidadEq = cantidadEq / 1000; }
        } else if (/(?:^| )G(?:$| )/.test(unidadPdfN) && !/(?:^| )KG(?:$| )/.test(unidadPdfN)) {
          unidad = 'KG';
          cantidad = cantidad / 1000;
          if (cantidadEq != null) { cantidadEq = cantidadEq / 1000; }
        }
        out.push({
          fecha: f.fecha,
          reparto: f.reparto,
          reparto_num: f.reparto_num || ((String(f.reparto).match(/\d+/) || [])[0] || ''),
          reparto_del_pdf: f.reparto_del_pdf || '',
          municipio: f.municipio || '',
          establecimiento: f.establecimiento,
          menu: f.menu,
          cupo: f.cupo,
          producto: nombreFull,
          columna: c.columna,
          unidad: unidad,
          unidadPdf: c.unidad,
          cantidad: cantidad,
          cantidadEq: cantidadEq,
          extra: c.extra ? String(cantidad) : '',
          hoja: f.hoja,
          matriz: true
        });
      });
    });
    return out;
  }
  function celdaCerca(linea, x) {
    var mejor = null, dist = 30;
    (linea.Celdas || []).forEach(function (r) {
      var d = Math.abs(r.X - x);
      if (d < dist) { dist = d; mejor = String(r.Texto || '').trim(); }
    });
    return mejor || '';
  }

  // Un pedido (escuela + menú) tiene un solo cupo. Si un producto viene con otro cupo
  // (pan doble: 668 sobre un pedido de 334) se usa el cupo del pedido; si no, ese
  // producto quedaba aparte, como si fuera de otro establecimiento.
  function unificarCupoPedido(filas) {
    var grupos = {};
    filas.forEach(function (f) {
      if (!f.pedido || f.cupo == null || f.cupo === '') { return; }
      var k = [f.planilla, norm(f.establecimiento), f.pedido, norm(f.menu)].join('||');
      (grupos[k] = grupos[k] || []).push(f);
    });
    Object.keys(grupos).forEach(function (k) {
      var veces = {};
      grupos[k].forEach(function (f) { veces[f.cupo] = (veces[f.cupo] || 0) + 1; });
      var cupos = Object.keys(veces);
      if (cupos.length < 2) { return; }
      // El cupo del pedido es el que más se repite; si empatan, el menor.
      cupos.sort(function (a, b) { return (veces[b] - veces[a]) || (Number(a) - Number(b)); });
      var cupo = Number(cupos[0]);
      grupos[k].forEach(function (f) {
        if (Number(f.cupo) !== cupo) { f.cupo_producto = f.cupo; f.cupo = cupo; }
      });
    });
    return filas;
  }

  // ---------- aplanar planillas del Excel ----------
  function filasExcelPlanillas(datos) {
    var out = [];
    (datos.planillas || []).forEach(function (pl, pi) {
      (pl.filas || []).forEach(function (f, fi) {
        out.push({
          i: pi + ':' + fi,
          planilla: pi,
          reparto: pl.reparto || '',
          hoja: pl.hoja || pl.reparto || '',
          fecha: datos.fecha || fecha(f.fecha),
          establecimiento: f.establecimiento || '',
          // La "Lista de Materiales" del PDF se corresponde con el
          // "Nombre Corto Menú" del Excel (ej. COMEDOR LANUS INV. PRIMARIA 2
          // == COM 2 Primaria: Comedor/Vianda Lanus), no con el Tipo Menú.
          menu: f.menu_corto || f.menu || '',
          menu_tipo: f.menu || '',
          menu_corto: f.menu_corto || '',
          material: f.material || '',
          observacion: f.observacion || '',
          cupo: f.cupo,
          producto: f.producto || '',
          unidad: f.unidad || '',
          cantidad: f.cantidad,
          extra: f.extra || f.observacion_pedido || f.observacion_remito || '',
          pedido: f.pedido || '',
          observacion_pedido: f.observacion_pedido || '',
          observacion_remito: f.observacion_remito || ''
        });
      });
    });
    return unificarCupoPedido(out);
  }

  function estKey(v) {
    var k = claveColegio(v);
    return k || norm(v);
  }
  // Establecimientos que aparecen varias veces con menús/cupos distintos:
  // R18/R20/R22 CPII (dos menús COM y dos DMC), CEAT 1 y CE 4 (comedor, DMC,
  // maternal, patológico...). Agrupar sólo por establecimiento juntaba esas
  // ocurrencias y mezclaba/sumaba sus filas. Esta clave mantiene separado
  // cada menú/cupo sin tocar los demás repartos/establecimientos.
  function esEstablecimientoSeparado(f) {
    if (!f) { return false; }
    var e = norm(f.establecimiento || '');
    if (/CPII/.test(e)) {
      var r = repartoKey(f.reparto);
      return r === '18' || r === '20' || r === '22';
    }
    return /CEAT\s*1|CE\s*4/.test(e);
  }
  function familiaMenuSeparado(f) {
    var m = norm((f && (f.menu_corto || f.menu)) || '');
    if (/DMC/.test(m)) { return 'DMC'; }
    // El Excel escribe "JARDIN LANUS COMEDOR VERANO..." y el PDF
    // "COM 8 Jardin...": ambos deben caer en la misma familia COM.
    if (/^COM|\bCOMEDOR\b|COMAPLV|COMCVIAC|COMPBS|COMR/.test(m)) { return 'COM'; }
    var d = menuDatos(m);
    return d.tipo || m.slice(0, 24) || 'SINMENU';
  }
  function cupoClaveSeparado(f) {
    var cupo = f.cupo == null || f.cupo === '' ? '' : String(f.cupo);
    var m = norm((f && (f.menu_corto || f.menu)) || '');
    // El Excel escribe "COMEDOR MATERNAL LANUS 12 a 24 - 8" / "6 a 12 - 8"
    // y el Odoo "COM 8 Maternal: ..." / "COM 8 Maternal1: ...".
    // Mapeo confirmado (CE4/R12): Maternal1 (Odoo) = 12 a 24 (Excel, cupo 55)
    // y Maternal (Odoo) = 6 a 12 (Excel, cupo 10). La clave unifica por
    // franja+número de menú aunque el cupo impreso difiera entre fuentes.
    var ex = /^COMEDOR MATERNAL LANUS (12 A 24|6 A 12) (\d{1,2})$/.exec(m);
    if (ex) { return 'MAT' + ex[1].replace(/\s+/g, '') + '-' + ex[2]; }
    var od = /^COM (\d{1,2}) (MATERNAL1?) COMEDOR VIANDA LANUS$/.exec(m);
    if (od) {
      var franja = od[2] === 'MATERNAL1' ? '12 A 24' : '6 A 12';
      return 'MAT' + franja.replace(/\s+/g, '') + '-' + od[1];
    }
    return cupo;
  }
  function esCupoMaternalUnificado(f) {
    return /^MAT(?:12A24|6A12)-\d+$/.test(cupoClaveSeparado(f));
  }
  // El cupo normalizado sólo cambia en equivalencias conocidas como la de
  // arriba; se usa para no marcar como diferencia un cupo que ya unificamos.
  function cupoEquivalenteFilas(f, o) {
    if (cupoClaveSeparado(f) === cupoClaveSeparado(o)) { return true; }
    return esEquivalente('est', f && f.establecimiento, o && o.establecimiento, f && f.cupo, o && o.cupo);
  }
  function estKeyFila(f) {
    var base = estKey(f && f.establecimiento);
    if (!esEstablecimientoSeparado(f)) { return base; }
    return base + '|' + familiaMenuSeparado(f) + '|' + cupoClaveSeparado(f);
  }
  function clave(f, usarReparto) {
    var partes = [f.fecha || '', estKeyFila(f), norm(f.producto), uni(f.unidad)];
    if (usarReparto && f.reparto) { partes.splice(1, 0, norm(f.reparto)); }
    return partes.join('|');
  }
  function cantIgual(a, b) { return a == null || b == null ? a === b : Math.abs(a - b) <= 0.0051; }
  // Excel usa "R SAM 1" y Odoo a veces "SAM 1": comparamos por la clave numérica
  // (o por el nombre si no hay números) para no perder filas de Odoo.
  function repartoKey(v) {
    // Ojo: "R SAM 1", "SAM 1" y "SAM1" (reparto SAM) NO son "R1".
    // El PDF escribe "SAM1" sin espacio: una clave puramente numérica lo
    // mezclaba con la ola 1 (Comedor Esperanza aparecía en R1).
    var s = String(v || '').trim().replace(/^rsam/i, 'SAM').replace(/^r[\s._-]+/i, '');
    if (/^SAM(?:\b|\d)/i.test(s)) { return 'SAM-' + (s.match(/\d+/) || [])[0] || norm(s); }
    if (/^[A-Za-zÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑ\s]*$/i.test(s)) { return norm(s); }
    return (s.match(/\d+/) || [])[0] || norm(s);
  }
  function mismoReparto(a, b) {
    var ka = repartoKey(a), kb = repartoKey(b);
    return !!ka && !!kb && ka === kb;
  }
  // Los menús del Excel y del PDF usan nombres distintos para lo mismo:
  //   Excel: COMEDOR LANUS INV. PRIMARIA 2
  //   PDF:   COM 2 Primaria: Comedor/Vianda Lanus
  // Se comparan por tipo + colegio + nivel + número, no por texto literal.
  function menuDatos(v) {
    var n = norm(v) || '';
    // "6-8", "9-11" y "12 a 24" son grados/franjas, no el número del menú.
    // norm() ya convirtió "6-8" en "6 8" y "12 a 24" en "12 A 24".
    var sinRangos = n.replace(/\b\d+\s+(?:A\s+)?\d+\b/g, ' ');
    var prefijo = sinRangos.split(':')[0];
    var pat = /PATOLOG|PATOL|CVIAC|APLV|PIL|BAJO SODIO|DMCPC|COMPBS|COMCVIAC|COMAPLV|DMCPIL|CELIACO|SIN\s*TACC|GLUTEN/.test(n);
    var tipo = '';
    if (/^(COMEDOR|COM|COMALT|COMPBS|COMPC|COMCVIAC|COMAPLV|COMR)\b/.test(prefijo)) { tipo = 'COMEDOR'; }
    else if (/^(VIANDA|VIA)\b/.test(prefijo)) { tipo = 'VIANDA'; }
    else if (/^DMC/.test(prefijo)) { tipo = 'DMC'; }
    else if (/^(LCG|LISTO)\b/.test(n)) { tipo = 'LISTO'; }
    else if (/^SAM\b/.test(prefijo)) { tipo = 'SAM'; }
    else { tipo = prefijo.split(' ')[0] || ''; }
    var nivel = '';
    if (/\b(JARDIN|PRIMARIA|SECUNDARIA|MATERNAL)\d*\b/.test(sinRangos)) {
      nivel = (sinRangos.match(/\b(JARDIN|PRIMARIA|SECUNDARIA|MATERNAL)\d*\b/) || [])[0].replace(/\d+$/, '');
    }
    var descartar = /^(DE|DEL|LA|EL|LOS|LAS|Y|CON|SIN|AL|UNA|PARA|EN|MENU|COMEDOR|COM|VIANDA|VIA|DMC|LISTO|CONSUMO|LCG|SAM|PATOLOG|PATOLOGICO|PATOLOGIAS|PATOL|PBS|PC|CVIAC|APLV|PIL|BAJO|SODIO|JARDIN|PRIMARIA|SECUNDARIA|MATERNAL|INV|MODIFICADO|VERANO|OPC|ALT|ARROZ|MOLINOS|TOMATE|APARTE|INICIAL|LUNES|MARTES|MIERCOLES|JUEVES|VIERNES|SABADO|DOMINGO|UNIVERSAL|FRIAS|CALIENTES|CELIACO|GLUTEN|TACC|N)$/;
    var escuela = [], nums = [];
    sinRangos.split(' ').forEach(function (t) {
      if (!t || descartar.test(t)) { return; }
      if (/^\d{1,2}$/.test(t)) { nums.push(t); return; }
      if (/^\d+$/.test(t)) { return; }
      if (/^(JARDIN|PRIMARIA|SECUNDARIA|MATERNAL)\d*$/.test(t)) { return; }
      if (/^(COMEDOR|COM|VIANDA|VIA|DMC|LCG|LISTO|SAM)/.test(t)) { return; }
      if (/^(PATOLOG|PBS|CVIAC|APLV|PIL)/.test(t)) { return; }
      if (escuela.indexOf(t) < 0) { escuela.push(t); }
    });
    return { tipo: tipo, pat: pat, escuela: escuela, nivel: nivel, num: nums };
  }
  function eqKey(tipo, a, b, ca, cb) {
    var na = norm(a), nb = norm(b);
    if (!na || !nb) { return ''; }
    var pa = { n: na, c: ca == null ? '' : String(ca) };
    var pb = { n: nb, c: cb == null ? '' : String(cb) };
    var p1 = pa, p2 = pb;
    if (pa.n > pb.n || (pa.n === pb.n && pa.c > pb.c)) { p1 = pb; p2 = pa; }
    var par = p1.n + '|' + p2.n;
    if (tipo === 'est' && (p1.c !== '' || p2.c !== '')) { par += '|' + p1.c + '|' + p2.c; }
    return 'eq:' + tipo + '|' + par;
  }
  function esEquivalente(tipo, a, b, ca, cb) {
    var k = eqKey(tipo, a, b, ca, cb);
    if (k && aprendidas[k]) { return true; }
    if (tipo === 'est' && (ca != null || cb != null)) {
      var k2 = eqKey(tipo, a, b);
      return !!(k2 && aprendidas[k2] && !aprendidas[k2]._cupos);
    }
    return false;
  }
  function cuposMapeadosEst(a, b) {
    var na = norm(a), nb = norm(b);
    var mapA = {}, mapB = {};
    if (!na || !nb) { return { a: mapA, b: mapB, hay: false }; }
    var p1 = na < nb ? na : nb, p2 = na < nb ? nb : na;
    var swapped = na > nb;
    var pref = 'eq:est|' + p1 + '|' + p2 + '|';
    var hay = false;
    for (var k in aprendidas) {
      if (k.indexOf(pref) !== 0 || !aprendidas[k] || !aprendidas[k]._cupos) { continue; }
      var parts = k.slice(pref.length).split('|');
      if (parts.length >= 2) {
        hay = true;
        var ca = swapped ? parts[1] : parts[0];
        var cb = swapped ? parts[0] : parts[1];
        mapA[ca] = cb; mapB[cb] = ca;
      }
    }
    return { a: mapA, b: mapB, hay: hay };
  }
  function estEquivalente(a, b, ca, cb) {
    if (!a || !b) { return false; }
    var ka = norm(a), kb = norm(b);
    var sa = ca == null ? '' : String(ca), sb = cb == null ? '' : String(cb);
    if (sa || sb) {
      var m = cuposMapeadosEst(a, b);
      if (m.hay) {
        if (esEquivalente('est', a, b, ca, cb)) { return true; }
        if ((m.a[sa] && m.a[sa] !== sb) || (m.b[sb] && m.b[sb] !== sa)) { return false; }
        if (m.a[sa] || m.b[sb]) { return false; }
        // cupos no involucrados en mapeo manual: mantener equivalencia por nombre
      }
    }
    if (ka === kb) { return true; }
    if (estKey(a) === estKey(b)) { return true; }
    return esEquivalente('est', a, b, ca, cb);
  }
  function extraEquivalente(a, b) {
    var na = norm(a || ''), nb = norm(b || '');
    if (na === nb) { return true; }
    var par = na < nb ? na + '|' + nb : nb + '|' + na;
    return !!aprendidas['apr:extra|||' + par] || !!aprendidas[eqKey('extra', a, b)];
  }
  function menuEquivalente(a, b) {
    if (esEquivalente('menu', a, b)) { return true; }
    var na = norm(a), nb = norm(b);
    if (!na || !nb) { return na === nb; }
    if (na === nb) { return true; }
    var A = menuDatos(a), B = menuDatos(b);
    var tipoOk = A.tipo === B.tipo ||
      (A.pat && B.pat && /^(COMEDOR|VIANDA)$/.test(A.tipo) && /^(COMEDOR|VIANDA)$/.test(B.tipo));
    if (!A.tipo || !B.tipo || !tipoOk) { return false; }
    if (A.pat !== B.pat) { return false; }
    if (A.escuela.length && B.escuela.length &&
        !A.escuela.some(function (x) { return B.escuela.indexOf(x) >= 0; })) { return false; }
    if (A.nivel && B.nivel && A.nivel !== B.nivel) { return false; }
    if ((A.num.length || B.num.length) &&
        !A.num.some(function (x) { return B.num.indexOf(x) >= 0; })) { return false; }
    return true;
  }
  function menuFamilia(v) {
    var m = menuDatos(v);
    return m.tipo + (m.pat ? '|PAT' : '');
  }
  function puntosProducto(a, b) {
    // El PDF trunca con "..." (LECHE LARGA VIDA ENT...): se limpia en ambos
    // lados para que la comparación no dependa de qué lado venga el texto.
    var na = norm(a).replace(/\.{2,}|…/g, ' ');
    var nb = norm(b).replace(/\.{2,}|…/g, ' ');
    if (!na || !nb) { return 0; }
    if (na === nb) { return 1; }
    function tokens(s) {
      return s.split(' ').filter(function (t) {
        return t.length > 1 && !/^\d+$/.test(t) &&
          !/^(KG|KGS|GRS|GR|G|UN|UNIDADES|UNIDAD|L|CC|ML|X\d+[A-Z]*)$/.test(t) &&
          // Relleno y palabras que en el PDF vienen del menú pegado al producto.
          // TACC/CELIACO/GLUTEN son etiquetas dietéticas, no el producto:
          // compartir "SIN TACC" no puede emparejar TÉ con BUDIN.
          !/^(DE|DEL|LA|EL|LOS|LAS|Y|CON|SIN|AL|UNA|PARA|EN|VIANDA|COMEDOR|ALIMEN|ALIMENTACION|PATOL|PATOLOGICO|COMVIAC|CVIAC|DMC|MENU|TACC|CELIACO|GLUTEN)$/.test(t);
      });
    }
    var ta = tokens(na), tb = tokens(nb);
    if (!ta.length || !tb.length) { return 0; }
    var inter = 0;
    ta.forEach(function (t) {
      if (tb.some(function (x) {
        // Ojo: no bajar a 3 letras. "ENT" de LECHE LARGA VIDA ENT... NO es
        // "ENTERA" de Leche Fresca entera: son productos distintos
        // (fresca vs larga vida) y deben quedar como filas separadas.
        return x === t || (x.length > 3 && t.length > 3 && (x.indexOf(t) === 0 || t.indexOf(x) === 0));
      })) { inter++; }
    });
    var p = inter / Math.min(ta.length, tb.length);
    if (na.indexOf(nb) === 0 || nb.indexOf(na) === 0) { p = Math.max(p, 0.9); }
    return p;
  }
  // Compartir una palabra (por ejemplo POLLO) no alcanza: una tarta y un
  // sandwich son productos distintos aunque tengan el mismo relleno y cupo.
  function tiposProducto(v) {
    var n = norm(v), out = [];
    if (/\bTARTA\b/.test(n)) { out.push('TARTA'); }
    if (/\b(SANDWICH|SANDWIC|SAND)\b/.test(n)) { out.push('SANDWICH'); }
    if (/\b(MILANESA|MILANE)\b/.test(n)) { out.push('MILANESA'); }
    if (/\bEMPANAD/.test(n)) { out.push('EMPANADA'); }
    // "PAN BLANCO" dentro de un sandwich es parte del sandwich, no un pan.
    if (/\bPAN\b/.test(n) && !/SANDWICH|SANDWIC|\bSAND\b|MILANESA|MILANE/.test(n)) { out.push('PAN'); }
    if (/\bPOLLO\s+(PATA|MUSLO)\b/.test(n)) { out.push('POLLO_PATA'); }
    return out;
  }
  // Sirve para emparejar la fila del Excel con la de Odoo aunque el nombre no
  // sea idéntico. La equivalencia (marca Producto) se decide aparte.
  function esViandaGenerica(v) {
    var n = norm(v).replace(/\s+/g, ' ').trim();
    if (!n) { return false; }
    // "VIANDA SIN TACC" / "VIANDA CELIACA" / "VIANDA" (placeholder Odoo)
    if (/^VIANDA\b/.test(n) && !/\b(POLLO|CARNE|PESCADO|CERDO|MILANESA|TARTA|EMPANADA|OMELET|ARROZ|FIDEO|PASTA|HAMBURGUESA|PIZZA)\b/.test(n)) { return true; }
    return false;
  }
  function familiaProducto(v) {
    var n = norm(v);
    if (esViandaGenerica(v)) { return 'VIANDA'; }
    if (/LECHE/.test(n)) { return 'LECHE'; }
    if (/\bAZUCAR\b/.test(n) && /\b1\s*K(?:G|GS)?\b|\bX\s*1\s*K(?:G|GS)?\b/.test(n) && !/SIN\s+AZUCAR/.test(n)) { return 'AZUCAR'; }
    if (/CEBOLLA|CEBOL/.test(n)) { return 'CEBOLLA'; }
    if (/\bTARTA\b/.test(n)) { return 'TARTA'; }
    if (/SANDWICH|SANDWIC|\bSAND\b/.test(n)) { return 'SANDWICH'; }
    if (/MILANESA|MILANE/.test(n)) { return 'MILANESA'; }
    if (/EMPANAD/.test(n)) { return 'EMPANADA'; }
    if (/\bPAN\b/.test(n)) { return 'PAN'; }
    return '';
  }
  function categoriaProducto(v) {
    var n = norm(v);
    if (!n) { return ''; }
    // Platos/preparaciones: no forzar categor?a por ingrediente suelto.
    var preparado = /\b(SANDWICH|SANDWIC|MILANESA|TARTA|EMPANADA|VIANDA|PIZZA|GUISO|TORTILLA|OMELET|BUDIN|HAMBURGUESA|CROQUETA|ALBONDIGA|ESTOFADO|SOPA|PURE|ARROZ\s+CON|FIDEO\s+CON)\b/.test(n) || esViandaGenerica(v);
    if (/\b(MANZANA|NARANJA|MANDARINA|BANANA|PERA|FRUTILLA|DURAZNO|CIRUELA|KIWI|UVA|MELON|SANDIA|FRUTA)\b/.test(n)) { return 'FRUTA'; }
    if (/\b(LECHUGA|ZANAHORIA|ZAPALLO|ACELGA|REMOLACHA|ESPINACA|BROCOLI|COLIFLOR|CHOCLO|REPOLLO|PEPINO|TOMATE)\b/.test(n) && !preparado) { return 'VERDURA'; }
    if (/\b(TOMATE|ENSALADA)\b/.test(n) && !preparado) { return 'VERDURA'; }
    if (/\bSAL\s+FINA|\bSAL\s+GRUESA|\bSAL\b/.test(n) && !preparado && !/\b(SALSA|ENSALADA)\b/.test(n)) { return 'SAL'; }
    if (/\bACEITE\b/.test(n) && !preparado) { return 'ACEITE'; }
    if (/\bAZUCAR\b/.test(n) && !preparado) { return 'AZUCAR'; }
    if (/\b(LECHE|YOGUR|YOGHURT|QUESO|RICOTA|MANTECA|CREMA)\b/.test(n) && !preparado) { return 'LACTEO'; }
    if (/\b(HUEVO|HUEVOS)\b/.test(n) && !preparado) { return 'HUEVO'; }
    if (/\b(PAN|FIGAZA)\b/.test(n) && !preparado) { return 'PAN'; }
    if (/\b(POLLO|CARNE|CERDO|PESCADO|ATUN)\b/.test(n) && !preparado) { return 'CARNE'; }
    if (/\b(FIDEO|ARROZ|POLENTA|LENTEJA|POROTO|GARBANZO|HARINA)\b/.test(n) && !preparado) { return 'SECO'; }
    if (/\b(AGUA|JUGO|BEBIDA)\b/.test(n) && !preparado) { return 'BEBIDA'; }
    return '';
  }
  function categoriasCompatibles(a, b) {
    if (!a || !b) { return true; }
    if (a === b) { return true; }
    var pares = {
      'FRUTA|VERDURA': true, 'VERDURA|FRUTA': true
    };
    return !!pares[a + '|' + b];
  }
  function productosEquivalentes(a, b) {
    if (esEquivalente('prod', a, b)) { return true; }
    var famA = familiaProducto(a), famB = familiaProducto(b);
    if (famA && famA === famB && famA === 'AZUCAR') { return true; }
    var ta = tiposProducto(a), tb = tiposProducto(b);
    var mismoTipo = !!(ta.length && tb.length && ta.some(function (x) { return tb.indexOf(x) >= 0; }));
    // Vianda genérica (Odoo: "VIANDA SIN TACC") puede ser sandwich/milanesa/plato.
    var viandaGenA = esViandaGenerica(a), viandaGenB = esViandaGenerica(b);
    if (viandaGenA !== viandaGenB) {
      var otro = viandaGenA ? b : a;
      var famOtro = familiaProducto(otro);
      if (['SANDWICH','MILANESA','TARTA','EMPANADA'].indexOf(famOtro) >= 0) { return true; }
      if (!famOtro || famOtro === 'VIANDA') { return true; }
    }
    // Si ambos son del mismo tipo (Pan de Salvado DMC / PAN NEGRO UN 50GR)
    // alcanza con 0.45; si no hay tipo conocido (LECHE, ACEITE, ...) se exige
    // 0.6 para no dar por iguales productos distintos.
    if (puntosProducto(a, b) < (mismoTipo ? 0.45 : 0.6)) { return false; }
    if (!ta.length || !tb.length) { return true; }
    return mismoTipo;
  }
  function planillaPorReparto(rep) {
    var i;
    for (i = 0; i < PLANILLAS.length; i++) {
      if (mismoReparto(PLANILLAS[i].reparto, rep)) { return i; }
    }
    return -1;
  }
  function finalizarComparacion(resultados, izq, der, nombreOdoo) {
    resultados.forEach(function (d) {
      if (Object.prototype.hasOwnProperty.call(aprendidas, firma(d))) { d.ign = true; }
      (d.marcas || []).forEach(function (m) {
        if (aprendidaActiva(d, m)) { m.ign = true; }
      });
    });
    var sobrantes = resultados.filter(function (d) { return d.der && !d.izq; });
    var conDifExcel = resultados.filter(function (d) { return d.izq && marcasActivas(d).length && !d.ign; }).length;
    var conDifSolo = sobrantes.filter(function (d) { return !d.ign && marcasActivas(d).length; }).length;
    var porPlanilla = {};
    resultados.forEach(function (d) {
      var p = d.izq ? d.izq.planilla : (d.der ? planillaPorReparto(d.der.reparto) : -1);
      var rep = d.izq ? d.izq.reparto : (d.der ? d.der.reparto : '');
      porPlanilla[p] = porPlanilla[p] || { reparto: rep, total: 0, dif: 0 };
      porPlanilla[p].total++;
      if (marcasActivas(d).length && !d.ign) { porPlanilla[p].dif++; }
    });
    return {
      filas: resultados, sobrantes: sobrantes, porPlanilla: porPlanilla, odoo: nombreOdoo,
      resumen: {
        filasExcel: izq.length, filasOdoo: der.length,
        conDiferencias: conDifExcel + conDifSolo,
        sinDiferencias: Math.max(0, izq.length - conDifExcel),
        soloOdoo: sobrantes.length
      }
    };
  }

  // ---------- comparación ----------
  function comparar(datos, filasOdoo, nombreOdoo) {
    var izq = filasExcelPlanillas(datos);
    if ((filasOdoo || []).some(function (f) { return f.matriz; })) {
      return compararMatriz(izq, filasOdoo || [], nombreOdoo);
    }
    var der = filasOdoo || [];
    var usarReparto = der.some(function (f) { return f.reparto && /^R/i.test(f.reparto); });
    var mapa = {};
    der.forEach(function (f, i) {
      var k = clave(f, usarReparto);
      (mapa[k] = mapa[k] || []).push({ f: f, usada: false, i: i });
    });

    var resultados = [];
    izq.forEach(function (f) {
      var k = clave(f, usarReparto);
      var grupo = mapa[k] || [];
      var candidato = null;
      for (var i = 0; i < grupo.length; i++) {
        if (!grupo[i].usada && cantIgual(grupo[i].f.cantidad, f.cantidad)) { candidato = grupo[i]; break; }
      }
      if (!candidato) {
        for (var j = 0; j < grupo.length; j++) { if (!grupo[j].usada) { candidato = grupo[j]; break; } }
      }
      var marcas = [], d = {
        izq: f, der: candidato ? candidato.f : null, marcas: marcas,
        usada: !!candidato, ign: false
      };
      if (candidato) {
        candidato.usada = true;
        var o = candidato.f;
        if (!cantIgual(f.cantidad, o.cantidad)) { marcas.push({ tipo: 'cant', txt: 'Cantidad' }); }
        if (!extraEquivalente(f.extra, o.extra)) { marcas.push({ tipo: 'extra', txt: 'Extra / Obs.' }); }
        if (!menuEquivalente(f.menu, o.menu)) { marcas.push({ tipo: 'menu', txt: 'Menú' }); }
        if (f.cupo != null && o.cupo != null && !cantIgual(f.cupo, o.cupo) && !cupoEquivalenteFilas(f, o)) { marcas.push({ tipo: 'cupo', txt: 'Cupo' }); }
        if (norm(f.reparto) !== norm(o.reparto)) { marcas.push({ tipo: 'reparto', txt: 'Reparto' }); }
      } else {
        marcas.push({ tipo: 'falta', txt: 'Falta en Odoo' });
      }
      resultados.push(d);
    });

    var sobrantes = [];
    der.forEach(function (f, i) {
      var grupo = mapa[clave(f, usarReparto)] || [];
      var usada = grupo.some(function (g) { return g.usada && g.i === i; });
      if (!usada) {
        resultados.push({ der: f, izq: null, marcas: [{ tipo: 'solo', txt: 'Solo en Odoo' }], usada: true, ign: false });
      }
    });
    return finalizarComparacion(resultados, izq, der, nombreOdoo);
  }

  // El PDF "Lista de Productos" no usa las mismas palabras para el menu ni
  // para el producto: se empareja por reparto + establecimiento + similitud
  // del nombre de producto, y se marcan las diferencias encontradas.
  function compararMatriz(izq, der, nombreOdoo) {
    var porClave = {}, porEst = {}, usadas = {}, resultados = [];
    function claveMat(f) { return repartoKey(f.reparto) + '|' + estKeyFila(f); }
    function mismoEstCandidato(f, o) {
      if (estKeyFila(f) === estKeyFila(o) || estEquivalente(f.establecimiento, o.establecimiento, f.cupo, o.cupo)) { return true; }
      return esEquivalente('est', f.establecimiento, o.establecimiento, f.cupo, o.cupo);
    }
    izq.forEach(function (f, i) {
      var k = claveMat(f);
      (porClave[k] = porClave[k] || []).push(i);
      var ek = estKeyFila(f);
      (porEst[ek] = porEst[ek] || []).push(i);
    });
    function candidatosPara(o) {
      var k = claveMat(o);
      var cand = (porClave[k] || []).filter(function (i) { return !usadas[i]; });
      // No mezclar establecimientos iguales de distintos repartos/zonas.
      if (!cand.length) {
        var ek = estKeyFila(o);
        cand = (porEst[ek] || []).filter(function (i) {
          if (usadas[i]) { return false; }
          var f = izq[i];
          return !repartoKey(f.reparto) || !repartoKey(o.reparto) || mismoReparto(f.reparto, o.reparto);
        });
      }
      if (!cand.length) {
        cand = [];
        for (var i = 0; i < izq.length; i++) {
          if (usadas[i]) { continue; }
          var f = izq[i];
          var okRep = !repartoKey(f.reparto) || !repartoKey(o.reparto) || mismoReparto(f.reparto, o.reparto);
          if (okRep && mismoEstCandidato(f, o)) { cand.push(i); }
        }
      }
      return cand;
    }
    function scoreCandidato(i, o, exigirMenu) {
      var f = izq[i];
      var sim = puntosProducto(o.producto, f.producto);
      var famO = familiaProducto(o.producto), famF = familiaProducto(f.producto);
      var catO = categoriaProducto(o.producto), catF = categoriaProducto(f.producto);
      var eqManual = esEquivalente('prod', f.producto, o.producto);
      var mEqPre = menuEquivalente(f.menu, o.menu);
      var viandaGenO = esViandaGenerica(o.producto), viandaGenF = esViandaGenerica(f.producto);
      var famOtroVianda = viandaGenO ? famF : famO;
      var viandaCompat = (viandaGenO !== viandaGenF) && (
        ['SANDWICH','MILANESA','TARTA','EMPANADA','VIANDA'].indexOf(famOtroVianda) >= 0
      );
      var simOk = sim >= 0.45 || (famO && famO === famF) || eqManual || viandaCompat;

      // Nunca emparejar categor?as incompatibles (ej. fruta vs sal).
      if (!eqManual && !categoriasCompatibles(catO, catF)) { return null; }
      // En los menús maternales equivalentes el menú es igual, pero eso no debe
      // hacer que cualquier producto se empareje con cualquier otro. Sólo afines.
      // Si hay un cruce manual por cupo para este par, respetarlo aunque el cupo difiera.
      var cupoMatOk = cupoClaveSeparado(f) === cupoClaveSeparado(o) || esEquivalente('est', f.establecimiento, o.establecimiento, f.cupo, o.cupo);
      if (esCupoMaternalUnificado(f) && cupoMatOk && !simOk) { return null; }
      // Vianda generica ("VIANDA SIN TACC") no debe emparejar con fruta/verdura.
      if (viandaGenO !== viandaGenF) {
        var otroFamV = viandaGenO ? famF : famO;
        var otroNomV = viandaGenO ? f.producto : o.producto;
        var esComida = ['SANDWICH','MILANESA','TARTA','EMPANADA','VIANDA'].indexOf(otroFamV) >= 0;
        var frutaOVerdura = /\b(MANDARINA|NARANJA|BANANA|MANZANA|PERA|FRUTILLA|FRUTA|TOMATE|LECHUGA|ZANAHORIA|PAPA|CEBOLLA|ZAPALLO|ACELGA|REMOLACHA)\b/.test(norm(otroNomV));
        if (!esComida && (frutaOVerdura || !otroFamV)) { return null; }
        if (!esComida && otroFamV) { return null; }
      }
      if (!simOk && !mEqPre) { return null; }
      var mEq = menuEquivalente(f.menu, o.menu);
      var mf = menuDatos(f.menu_corto || f.menu || ''), mo = menuDatos(o.menu || '');
      var mismaFamiliaMenu = !!(mf.tipo && mo.tipo && mf.tipo === mo.tipo && String(mf.num) === String(mo.num));
      var escuelaOverlap = !!(mf.escuela.length && mo.escuela.length && mf.escuela.some(function (x) { return mo.escuela.indexOf(x) >= 0; }));
      var altOpcional = /ALT|OPCIONAL/.test(norm(f.menu_corto || f.menu || '')) || /ALT|OPCIONAL/.test(norm(o.menu || ''));
      var comparableAlt = !mEq && !mismaFamiliaMenu && !!(mf.tipo && mo.tipo && mf.tipo === mo.tipo && escuelaOverlap && altOpcional && !mf.pat && !mo.pat);
      var patF = !!mf.pat, patO = !!mo.pat;
      var crossManual = esEquivalente('est', f.establecimiento, o.establecimiento, f.cupo, o.cupo);
      if (exigirMenu) {
        var fTieneMenu = !!norm(f.menu_corto || f.menu || '');
        var oTieneMenu = !!norm(o.menu || '');
        if (fTieneMenu && oTieneMenu && !mEq && !mismaFamiliaMenu && !comparableAlt && !crossManual) { return null; }
        // Prioridad: DMC/COMEDOR normales antes que patológicos.
        if (patF !== patO && !crossManual) { return null; }
      }
      var eqCant = cantIgual(f.cantidad, o.cantidad) ||
        (o.cantidadEq != null && cantIgual(o.cantidadEq, f.cantidad)) ||
        (f.cantidadEq != null && cantIgual(f.cantidadEq, o.cantidad));
      var pts = (simOk ? sim : 0) + (eqCant ? 0.3 : 0) +
        (uni(f.unidad) === uni(o.unidad) ? 0.15 : 0) +
        (mEq ? 0.25 : (mismaFamiliaMenu ? 0.12 : (comparableAlt ? 0.08 : 0))) +
        (eqManual ? 1 : 0) +
        (!patF && !patO ? 0.05 : 0) +
        (!simOk && mEqPre ? -0.2 : 0) +
        (crossManual ? 0.5 : 0);
      return { i: i, pts: pts };
    }
    function mejorMatch(o, exigirMenu) {
      var cand = candidatosPara(o);
      var mejor = -1, mejorPts = -1;
      cand.forEach(function (i) {
        var r = scoreCandidato(i, o, exigirMenu);
        if (r && r.pts > mejorPts) { mejorPts = r.pts; mejor = r.i; }
      });
      return { i: mejor, pts: mejorPts };
    }

    var asignado = new Array(der.length);
    function asignarGlobal(exigirMenu) {
      var pares = [];
      der.forEach(function (o, idx) {
        if (asignado[idx] != null) { return; }
        var cand = candidatosPara(o);
        cand.forEach(function (i) {
          var r = scoreCandidato(i, o, exigirMenu);
          if (r) { pares.push({ o: idx, i: i, pts: r.pts }); }
        });
      });
      pares.sort(function (a, b) { return b.pts - a.pts; });
      var oUsado = {}, iUsado = {};
      pares.forEach(function (p) {
        if (oUsado[p.o] || iUsado[p.i] || asignado[p.o] != null || usadas[p.i]) { return; }
        asignado[p.o] = p.i;
        usadas[p.i] = true;
        oUsado[p.o] = true;
        iUsado[p.i] = true;
      });
    }
    // Pasada 1: mismo menú/familia, asignación global por mejor puntaje.
    asignarGlobal(true);
    // Pasada 2: fallback para los no emparejados.
    asignarGlobal(false);

    der.forEach(function (o, idx) {
      var mejor = asignado[idx] != null ? asignado[idx] : -1;
      var d = {
        izq: mejor >= 0 ? izq[mejor] : null, der: o,
        marcas: [], usada: mejor >= 0, ign: false
      };
      if (mejor >= 0) {
        var f = izq[mejor];
        if (f.fecha && o.fecha && f.fecha !== o.fecha) { d.marcas.push({ tipo: 'fecha', txt: 'Fecha' }); }
        if (!cantIgual(f.cantidad, o.cantidad)) { d.marcas.push({ tipo: 'cant', txt: 'Cantidad' }); }
        if (uni(f.unidad) !== uni(o.unidad)) { d.marcas.push({ tipo: 'uni', txt: 'Unidad' }); }
        if (!productosEquivalentes(f.producto, o.producto)) { d.marcas.push({ tipo: 'prod', txt: 'Producto' }); }
        if (!extraEquivalente(f.extra, o.extra)) { d.marcas.push({ tipo: 'extra', txt: 'Extra / Obs.' }); }
        if (!menuEquivalente(f.menu, o.menu)) { d.marcas.push({ tipo: 'menu', txt: 'Menú' }); }
        if (f.cupo != null && o.cupo != null && !cantIgual(f.cupo, o.cupo) && !cupoEquivalenteFilas(f, o)) { d.marcas.push({ tipo: 'cupo', txt: 'Cupo' }); }
        if (!mismoReparto(f.reparto, o.reparto)) { d.marcas.push({ tipo: 'reparto', txt: 'Reparto' }); }
      } else {
        d.marcas.push({ tipo: 'solo', txt: 'Solo en Odoo' });
      }
      resultados.push(d);
    });
    izq.forEach(function (f, i) {
      if (!usadas[i]) {
        resultados.push({ izq: f, der: null, marcas: [{ tipo: 'falta', txt: 'Falta en Odoo' }], usada: false, ign: false });
      }
    });
    return finalizarComparacion(resultados, izq, der, nombreOdoo);
  }
  function zonaDeFila(f) {
    var z = norm((f && (f.municipio || f.municipio_nombre || f.zona)) || '');
    if (z) { return z; }
    var txt = norm([f && f.reparto, f && f.establecimiento, f && f.menu, f && f.menu_corto].filter(Boolean).join(' '));
    if (/\bLANUS\b/.test(txt)) { return 'lanus'; }
    if (/\bLOMAS\b/.test(txt)) { return 'lomas'; }
    if (/\bBROWN\b|ALMIRANTE BROWN\b/.test(txt)) { return 'brown'; }
    return 'sin-zona';
  }
  function zonaDeDiff(d) {
    var i = d && d.izq || {}, o = d && d.der || {};
    var z = zonaDeFila(o);
    if (z !== 'sin-zona') { return z; }
    return zonaDeFila(i);
  }
  function zonaEtiqueta(z) {
    var n = norm(z);
    if (!n || n === 'sin-zona') { return 'Sin zona'; }
    if (n === 'lanus') { return 'Lan?s'; }
    if (n === 'lomas') { return 'Lomas'; }
    if (n === 'brown') { return 'Brown'; }
    return String(z || '').trim().replace(/\s+/g, ' ').toLowerCase().replace(/\b\w/g, function (c) { return c.toUpperCase(); });
  }
  function zonaDeGrupo(grupo) {
    var filas = (grupo && grupo.filas) || [];
    for (var i = 0; i < filas.length; i++) {
      var z = zonaDeDiff(filas[i]);
      if (z !== 'sin-zona') { return z; }
    }
    return 'sin-zona';
  }
  function resumenCuposPorMunicipio(filas) {
    var grupos = {};
    (filas || []).forEach(function (d) {
      if (!d || !d.marcas || !d.marcas.some(function (m) { return m.tipo === 'cupo' && !m.ign; })) { return; }
      if (filaIgnorada(d)) { return; }
      var ref = d.izq || d.der || {};
      var muniRaw = (ref.municipio || ref.municipio_nombre || '').trim();
      var muniKey = muniRaw ? norm(muniRaw) : ('zona:' + zonaDeDiff(d));
      var muniNom = muniRaw ? muniRaw : zonaEtiqueta(zonaDeDiff(d));
      var est = (ref.establecimiento || '(sin establecimiento)').trim();
      var cupoI = d.izq && d.izq.cupo != null ? fmt(d.izq.cupo) : '';
      var cupoO = d.der && d.der.cupo != null ? fmt(d.der.cupo) : '';
      var ek = estKeyFila(ref) + '|' + norm(est);
      if (!grupos[muniKey]) { grupos[muniKey] = { nombre: muniNom, ests: {}, total: 0 }; }
      if (!grupos[muniKey].ests[ek]) {
        grupos[muniKey].ests[ek] = { nombre: est, cupoI: cupoI, cupoO: cupoO, n: 0 };
        grupos[muniKey].total++;
      }
      grupos[muniKey].ests[ek].n++;
      if (!grupos[muniKey].ests[ek].cupoI && cupoI) { grupos[muniKey].ests[ek].cupoI = cupoI; }
      if (!grupos[muniKey].ests[ek].cupoO && cupoO) { grupos[muniKey].ests[ek].cupoO = cupoO; }
    });
    return Object.keys(grupos).map(function (k) { return grupos[k]; })
      .sort(function (a, b) { return a.nombre.localeCompare(b.nombre); });
  }
  function htmlResumenCuposMunicipio(filas) {
    var resumen = resumenCuposPorMunicipio(filas);
    if (!resumen.length) { return ''; }
    var html = '<details class="menu-cmp" open><summary>Resumen por municipio: colegios con diferencia de cupo</summary>';
    html += '<div class="meta">';
    resumen.forEach(function (g) {
      var ests = Object.keys(g.ests).map(function (k) { return g.ests[k]; })
        .sort(function (a, b) { return norm(a.nombre).localeCompare(norm(b.nombre)); });
      html += '<div class="meta-fila cab"><span>' + esc(g.nombre) + '</span><span class="mk">Excel</span><span class="mk"></span><span class="mk">Odoo</span><span></span><span class="mk-casilla">Casos</span></div>';
      ests.forEach(function (e) {
        html += '<div class="meta-fila"><span>' + esc(e.nombre) + '</span><span class="mk">' + esc(e.cupoI || '?') + '</span><span class="mk">?</span><span class="mk">' + esc(e.cupoO || '?') + '</span><span class="uni">Difiere cupo</span><span class="mk-casilla">' + e.n + '</span></div>';
      });
    });
    html += '</div></details>';
    return html;
  }
  function firma(d) {
    var i = d.izq || {}, o = d.der || {};
    return estKeyFila(i.establecimiento ? i : o) + '|' + norm(i.producto || o.producto) + '|' +
      norm(i.unidad || o.unidad) + '|' + d.marcas.map(function (m) { return m.tipo; }).sort().join(',');
  }
  // Cada diferencia tiene su propia clave: así se puede marcar como no
  // importante "Cantidad" sin ocultar "Producto" (o al revés).
  // La clave aprendida es GENERAL: si se marca en un establecimiento/producto,
  // se aplica a cualquier otro con la misma diferencia (tipo + producto + unidad).
  function marcaKey(d, m) {
    return 'marca:' + firma(d) + '|' + (m && m.tipo ? m.tipo : (m ? m.txt : ''));
  }
    function marcaKeyAprendidaLegacy(d, m) {
    var i = d.izq || {}, o = d.der || {};
    var prod = norm(i.producto || o.producto || '');
    var unidad = uni(i.unidad || o.unidad || '');
    var tipo = m && m.tipo ? m.tipo : (m ? m.txt : '');
    var extra = '';
    if (tipo === 'menu') { extra = '|' + norm(menuDatos(i.menu || '').tipo) + '>' + norm(menuDatos(o.menu || '').tipo); }
    else if (tipo === 'cupo') { extra = '|' + norm(String(i.cupo == null ? '' : i.cupo)) + '>' + norm(String(o.cupo == null ? '' : o.cupo)); }
    else if (tipo === 'reparto') { extra = '|' + repartoKey(i.reparto) + '>' + repartoKey(o.reparto); }
    else if (tipo === 'prod') { extra = '|' + norm(i.producto || '') + '>' + norm(o.producto || ''); }
    else if (tipo === 'extra') {
      var ea = norm(i.extra || ''), eb = norm(o.extra || '');
      var par = ea < eb ? ea + '|' + eb : eb + '|' + ea;
      return 'apr:extra|||' + par;
    }
    return 'apr:' + tipo + '|' + prod + '|' + unidad + extra;
  }
  function marcaKeyAprendida(d, m) {
    var i = d.izq || {}, o = d.der || {};
    var prod = norm(i.producto || o.producto || '');
    var unidad = uni(i.unidad || o.unidad || '');
    var tipo = m && m.tipo ? m.tipo : (m ? m.txt : '');
    var zona = zonaDeDiff(d);
    // Aprendidas separadas por zona (Brown/Lan?s/Lomas/etc.) y aplicables a
    // todos los productos que difieren de la misma manera (clave por par normalizado).
    var extra = '';
    if (tipo === 'menu') {
      var ma = norm(menuDatos(i.menu || '').tipo), mb = norm(menuDatos(o.menu || '').tipo);
      extra = '|' + (ma < mb ? ma + '>' + mb : mb + '>' + ma);
    } else if (tipo === 'cupo') {
      var ca = norm(String(i.cupo == null ? '' : i.cupo)), cb = norm(String(o.cupo == null ? '' : o.cupo));
      extra = '|' + (ca < cb ? ca + '>' + cb : cb + '>' + ca);
    } else if (tipo === 'reparto') {
      var ra = repartoKey(i.reparto), rb = repartoKey(o.reparto);
      extra = '|' + (ra < rb ? ra + '>' + rb : rb + '>' + ra);
    } else if (tipo === 'prod') {
      var pa = norm(i.producto || ''), pb = norm(o.producto || '');
      extra = '|' + (pa < pb ? pa + '|' + pb : pb + '|' + pa);
      prod = '';
    } else if (tipo === 'extra') {
      var ea = norm(i.extra || ''), eb = norm(o.extra || '');
      var par = ea < eb ? ea + '|' + eb : eb + '|' + ea;
      return 'apr:extra|' + zona + '||' + par;
    }
    return 'apr:' + tipo + '|' + zona + '|' + prod + '|' + unidad + extra;
  }
  function aprendidaActiva(d, m) {
    return !!(aprendidas[marcaKeyAprendida(d, m)] || aprendidas[marcaKeyAprendidaLegacy(d, m)] || aprendidas[marcaKey(d, m)] || aprendidas[firma(d)]);
  }
  function marcasActivas(d) {
    return (d.marcas || []).filter(function (m) { return !m.ign && m.tipo !== 'falta'; });
  }
  function datosMarca(d, m) {
    var i = d.izq || {}, o = d.der || {};
    var esExtra = m && (m.tipo === 'extra' || m.txt === 'Extra / Obs.');
    return {
      tipo: m.txt,
      a: esExtra ? (i.extra || '(vacío)') : [i.producto, fmt(i.cantidad), i.unidad].filter(Boolean).join(' '),
      b: esExtra ? (o.extra || '(vacío)') : [o.producto, fmt(o.cantidad), o.unidad].filter(Boolean).join(' '),
      donde: [i.reparto || o.reparto, i.establecimiento || o.establecimiento].filter(Boolean).join(' · ')
    };
  }
  // Vuelve a calcular qué quedó marcado como no importante. Prende y también apaga:
  // antes sólo prendía, y por eso una fila ya marcada no se podía desmarcar.
  function reaplicarAprendidas() {
    (COMP ? COMP.filas : []).forEach(function (d) {
      d.ign = Object.prototype.hasOwnProperty.call(aprendidas, firma(d));
      (d.marcas || []).forEach(function (m) { m.ign = !!aprendidaActiva(d, m); });
    });
    recalcularConteos();
  }
  function menuIgnoradoSet() {
    var ign = {};
    Object.keys(aprendidas || {}).forEach(function (k) {
      if (k.indexOf('apr:menucmp|') !== 0) { return; }
      var p = k.split('|');
      // nuevo: apr:menucmp|zona|tipo|num|...
      // viejo: apr:menucmp|tipo|num|... (sin zona) => se mantiene como global legacy
      if (p.length >= 7) {
        ign[norm((p[1] || '') + '|' + (p[2] || '') + '|' + (p[3] || ''))] = true;
      } else {
        ign['legacy|' + norm((p[1] || '') + '|' + (p[2] || ''))] = true;
      }
    });
    return ign;
  }
  function aplicarMenuIgnoradas() {
    if (!COMP) { return; }
    var ign = menuIgnoradoSet();
    (COMP.filas || []).forEach(function (d) {
      var f = d.izq || d.der || {};
      var md = menuDatos(f.menu_corto || f.menu || '');
      var zona = zonaDeDiff(d);
      var mk = norm(zona + '|' + (md.tipo || '') + '|' + (md.num || ''));
      var mkLegacy = 'legacy|' + norm((md.tipo || '') + '|' + (md.num || ''));
      d._menuIgn = !!(ign[mk] || ign[mkLegacy]);
    });
  }
  function filaIgnorada(d) { return !!(d.ign || d._menuIgn); }
  function recalcularConteos() {
    if (!COMP) { return; }
    aplicarMenuIgnoradas();
    var porPlanilla = {}, conDifExcel = 0;
    COMP.filas.forEach(function (d) {
      var p = d.izq ? d.izq.planilla : (d.der ? planillaPorReparto(d.der.reparto) : -1);
      var rep = d.izq ? d.izq.reparto : (d.der ? d.der.reparto : '');
      porPlanilla[p] = porPlanilla[p] || { reparto: rep, total: 0, dif: 0 };
      porPlanilla[p].total++;
      var activa = !filaIgnorada(d) && marcasActivas(d).length;
      if (activa) { porPlanilla[p].dif++; if (d.izq) { conDifExcel++; } }
    });
    COMP.sobrantes = COMP.filas.filter(function (d) { return d.der && !d.izq; });
    var conDifSolo = COMP.sobrantes.filter(function (d) { return !filaIgnorada(d) && marcasActivas(d).length; }).length;
    COMP.porPlanilla = porPlanilla;
    COMP.resumen.conDiferencias = conDifExcel + conDifSolo;
    COMP.resumen.sinDiferencias = Math.max(0, COMP.resumen.filasExcel - conDifExcel);
  }

  // ---------- estado / render ----------
  var DATOS = null, COMP = null, PLANILLAS = [], SEL = 0, TODAS = {}, FILAS_EXCEL = [];
  var archivoJson = null, archivosOdoo = [];
  var filtro = 'todas', orden = 'reparto', busqueda = '', filtroEst = '', visibles = [], aprendidas = {};
  var APR_KEY = 'planillas.aprendidas.v1';

  function preparar() {
    DATOS = JSON.parse($('datos').textContent || '{}');
    PLANILLAS = DATOS.planillas || [];
    PLANILLAS.forEach(function (p, i) { p._i = i; });
    FILAS_EXCEL = filasExcelPlanillas(DATOS);
    COMP = DATOS.comparacion || null;
    var base = {};
    try { base = JSON.parse($('aprendidasGuardadas').textContent || '{}') || {}; } catch (e) { base = {}; }
    ['planillas.aprendidas.v1', 'planillas.aprendidas.backup.v1', 'planillas.aprendidas'].forEach(function (key) {
      try {
        var obj = JSON.parse(localStorage.getItem(key) || '{}') || {};
        Object.keys(obj).forEach(function (k) { base[k] = obj[k]; });
      } catch (e) { }
    });
    aprendidas = base || {};
    try {
      var todasEl = $('todasFechas');
      TODAS = todasEl ? JSON.parse(todasEl.textContent || '{}') : {};
    } catch (e) { TODAS = {}; }
    actualizarSubtitulo();
    llenarFiltrosPedido();
    llenarFechas();
    actualizarChips();
    refrescar();
  }

  function actualizarSubtitulo() {
    $('subtitulo').textContent = (DATOS.generado || '') + (DATOS.excel ? '  ·  ' + DATOS.excel : '') +
      (DATOS.fecha_txt ? '  ·  Fecha ' + DATOS.fecha_txt : '') +
      (DATOS.origen ? '  ·  ' + DATOS.origen : '');
  }

  function llenarFiltrosPedido() {
    function combo(id, valores) {
      var el = $(id);
      if (!el) { return; }
      while (el.options.length > 1) { el.removeChild(el.lastChild); }
      (valores || []).forEach(function (v) {
        if (!v || norm(v) === 'TODAS') { return; }
        var op = document.createElement('option');
        op.value = v; op.textContent = v; el.appendChild(op);
      });
    }
    combo('inRazonSocial', DATOS.razones_sociales);
    combo('inTipoMenu', DATOS.resumen && DATOS.resumen.menus);
    combo('inAgrupador', (DATOS.planillas || []).reduce(function (a, p) {
      (p.filas || []).forEach(function (f) { if (f.agrupador && a.indexOf(f.agrupador) < 0) { a.push(f.agrupador); } });
      return a;
    }, []));
    $('inFecha').value = DATOS.fecha || hoy();
  }

  function estadoPlanilla(i) {
    if (!COMP) { return 'ok'; }
    var p = COMP.porPlanilla[i];
    if (!p || !p.dif) { return 'ok'; }
    return 'dif';
  }
  function conteo(i) {
    if (!COMP) { return 0; }
    var p = COMP.porPlanilla[i];
    return p ? p.dif : 0;
  }
  function coincide(p) {
    if (busqueda) {
      var txt = norm(p.reparto + ' ' + (p.menus || []).join(' '));
      (p.filas || []).forEach(function (f) { txt += ' ' + norm(f.establecimiento + ' ' + f.producto + ' ' + (f.extra || '')); });
      if (txt.indexOf(busqueda) < 0) { return false; }
    }
    var d = conteo(p._i);
    if (filtro === 'diferencias') { return d > 0; }
    if (filtro === 'iguales') { return !!COMP && d === 0; }
    if (filtro === 'soloOdoo') {
      return (COMP ? COMP.sobrantes : []).some(function (s) { return planillaPorReparto(s.der && s.der.reparto) === p._i; });
    }
    if (filtro === 'sinOdoo') { return !COMP; }
    return true;
  }
  function refrescar() {
    visibles = PLANILLAS.filter(coincide);
    if (orden === 'reparto') {
      visibles.sort(function (a, b) { return norm(a.reparto).localeCompare(norm(b.reparto)); });
    } else if (orden === 'diferencias') {
      visibles.sort(function (a, b) { return conteo(b._i) - conteo(a._i); });
    } else {
      visibles.sort(function (a, b) { return norm((a.filas || [])[0] && a.filas[0].establecimiento).localeCompare(norm((b.filas || [])[0] && b.filas[0].establecimiento)); });
    }
    if (visibles.length && visibles.indexOf(PLANILLAS[SEL]) < 0) { SEL = visibles[0]._i; }
    renderLista(); renderDetalle();
  }
  function renderLista() {
    var el = $('lista');
    if (!visibles.length) { el.innerHTML = '<div class="vacio-lista">No hay planillas para este filtro.</div>'; }
    else {
      el.innerHTML = visibles.map(function (p) {
        var c = conteo(p._i);
        return '<button class="item ' + estadoPlanilla(p._i) + (p._i === SEL ? ' activo' : '') + '" data-i="' + p._i + '">' +
          '<span class="punto"></span><span class="nom">' + esc(p.reparto) + '</span>' +
          '<span class="cod">' + (p.filas || []).length + '</span>' +
          (c ? '<span class="cuenta">' + c + '</span>' : '') + '</button>';
      }).join('');
    }
    $('contador').textContent = visibles.length + ' / ' + PLANILLAS.length;
    Array.prototype.forEach.call(el.querySelectorAll('.item'), function (b) {
      b.addEventListener('click', function () { SEL = +b.dataset.i; renderLista(); renderDetalle(); });
    });
  }
  function actualizarChips() {
    var r = DATOS.resumen || {}, c = COMP ? COMP.resumen : null;
    var chips = [
      ['Fecha', DATOS.fecha_txt || DATOS.fecha || '—', ''],
      ['WAVE Odoo', COMP && COMP.wave ? COMP.wave : '—', COMP && COMP.wave ? '' : 'suave'],
      ['Planillas', r.planillas || PLANILLAS.length, ''],
      ['Establecimientos', r.establecimientos || '—', ''],
      ['Filas Excel', c ? c.filasExcel : (r.filas || 0), ''],
      ['Filas Odoo', c ? c.filasOdoo : '—', c && c.filasOdoo ? '' : 'suave'],
      ['Diferencias', c ? c.conDiferencias : '—', c && c.conDiferencias ? 'malo' : ''],
      ['Solo en Odoo', c ? c.soloOdoo : '—', c && c.soloOdoo ? 'ambar' : ''],
      ['Odoo', COMP ? COMP.odoo : 'sin cargar', COMP ? '' : 'suave']
    ];
    if (!PLANILLAS.length) { $('chips').innerHTML = ''; return; }
    $('chips').innerHTML = chips.filter(function (x) { return x[1] !== '—'; }).map(function (x) {
      return '<span class="chip ' + x[2] + '">' + esc(x[0]) + ': <b>' + esc(x[1]) + '</b></span>';
    }).join('');
  }
  function filasDe(i) {
    if (!COMP) {
      // Sin Odoo cargado mostramos igualmente las filas del Excel, con el
      // lado de Odoo vacío; antes quedaba todo vacío y parecía que no había productos.
      return FILAS_EXCEL.filter(function (f) { return i == null || f.planilla === i; })
        .map(function (f) { return { izq: f, der: null, marcas: [], ign: false }; });
    }
    if (i == null) { return COMP.filas || []; }
    return (COMP.filas || []).filter(function (d) {
      if (d.izq) { return d.izq.planilla === i; }
      // Las filas "Solo en Odoo" no tienen lado Excel: las ubicamos en su
      // planilla por reparto para que sus productos también se vean acá.
      return !!(d.der && planillaPorReparto(d.der.reparto) === i);
    });
  }
  // Íconos de línea (trazo 1.5), todos del mismo tamaño.
  function icono(d) {
    return '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + d + '</svg>';
  }
  var IC_IGUAL = icono('<path d="M20 6 9 17l-5-5"/>');
  var IC_ANT = icono('<path d="m15 18-6-6 6-6"/>');
  var IC_SIG = icono('<path d="m9 18 6-6-6-6"/>');
  var IC_CRUCE = icono('<path d="M8 3 4 7l4 4"/><path d="M4 7h16"/><path d="m16 21 4-4-4-4"/><path d="M20 17H4"/>');
  // El resaltador marca el dato exacto que no coincide entre Excel y Odoo.
  function resaltar(txt, si) { return si ? '<mark class="res">' + esc(txt) + '</mark>' : esc(txt); }
  function celda(d, lado) {
    var f = lado === 'izq' ? d.izq : d.der;
    if (!f) { return '<div class="celda vacia">&mdash;</div>'; }
    var dif = {};
    if (!d.ign) { (d.marcas || []).forEach(function (m) { if (!m.ign) { dif[m.tipo] = true; } }); }
    var prod = f.producto || '';
    var uniTxt = f.unidad || '';
    var extra = f.extra || '';
    var eqTxt = (f.cantidadEq != null && f.unidadPdf && !/^UN/i.test(String(f.unidadPdf))) ? 'Eq. unidades: ' + fmt(f.cantidadEq) + ' UN' : '';
    // Menú, cupo, reparto y municipio ya están en los títulos de arriba: en la fila
    // sólo aparecen si son justo lo que difiere. El detalle completo queda al pasar el mouse.
    var meta = [], completo = [];
    function dato(txt, tipo, siempre) {
      completo.push(txt);
      if (tipo && dif[tipo]) { meta.push(resaltar(txt, true)); }
      else if (siempre) { meta.push(esc(txt)); }
    }
    if (f.menu) { dato('Menú: ' + f.menu, 'menu'); }
    if (f.cupo != null) { dato('Cupo: ' + fmt(f.cupo), 'cupo'); }
    if (f.cupo_producto != null) { dato('Cupo de este producto en el pedido: ' + fmt(f.cupo_producto), ''); }
    if (f.reparto) {
      var otroRep = !!(f.reparto_del_pdf && f.reparto_del_pdf !== f.reparto);
      dato('Reparto: ' + f.reparto + (otroRep ? ' (PDF: ' + f.reparto_del_pdf + ')' : ''), 'reparto', otroRep);
    }
    if (f.municipio) { dato('Municipio: ' + f.municipio, ''); }
    if (f.hoja) { dato(f.hoja, 'fecha'); }
    if (f.material) { dato('Lista de Materiales: ' + f.material, '', true); }
    if (f.observacion) { dato('Observación: ' + f.observacion, '', true); }
    return '<div class="celda" title="' + esc(completo.join(' · ')) + '">' +
      '<span class="cant">' + resaltar(fmt(f.cantidad), dif.cant) + '</span>' +
      '<span class="uni">' + resaltar(uniTxt, dif.uni) + (eqTxt ? '<small class="uni">' + esc(eqTxt) + '</small>' : '') + '</span>' +
      '<span class="prod">' + resaltar(prod, dif.prod) + '</span>' +
      (extra ? '<span class="prod">Extra: ' + resaltar(extra, dif.extra) + '</span>' : '') +
      (meta.length ? '<span class="uni">' + meta.join(' · ') + '</span>' : '') +
      '</div>';
  }
  function casillaNoImportante(d) {
    if (!d.marcas.length) { return ''; }
    var i = d.izq || {}, o = d.der || {};
    var claves = (d.marcas || []).map(function (m) { return marcaKeyAprendida(d, m); }).filter(Boolean);
    var todas = claves.length > 0 && claves.every(function (k) { return !!aprendidas[k]; });
    var datos = {
      firma: claves.join('||'),
      tipo: d.marcas.map(function (m) { return m.txt; }).join(', '),
      a: [i.producto, fmt(i.cantidad), i.unidad].filter(Boolean).join(' '),
      b: [o.producto, fmt(o.cantidad), o.unidad].filter(Boolean).join(' '),
      donde: [i.reparto || o.reparto, i.establecimiento || o.establecimiento].filter(Boolean).join(' - ')
    };
    return '<label class="noimp" title="Marcar como no importante (aplica a todos los de la misma zona con la misma diferencia)">' +
      '<input type="checkbox" data-firma="' + esc(datos.firma) + '" data-multi="1" data-tipo="' + esc(datos.tipo) +
      '" data-a="' + esc(datos.a) + '" data-b="' + esc(datos.b) + '" data-donde="' + esc(datos.donde) + '"' +
      ((todas || d.ign) ? ' checked' : '') + '></label>';
  }
    function opcionesProdHtml(lista, actual) {
    var html = '<option value="">Elegir producto...</option>';
    var visto = {};
    (lista || []).forEach(function (p) {
      var n = norm(p);
      if (!n || visto[n]) { return; }
      visto[n] = true;
      var sel = norm(actual) === n ? ' selected' : '';
      html += '<option value="' + esc(p) + '"' + sel + '>' + esc(p) + '</option>';
    });
    return html;
  }
  function marcasHtml(d, ctx) {
    if (!d.marcas.length) {
      return COMP ? '<div class="marcas"><span class="m igual" title="Igual">' + IC_IGUAL + '</span></div>'
        : '<div class="marcas"><span class="m ign">&mdash;</span></div>';
    }
    var html = '<div class="marcas">' + d.marcas.map(function (m) {
      var cls = { cant: 'c-cant', extra: 'c-uni', uni: 'c-uni', fecha: 'c-desc', menu: 'c-desc', cupo: 'c-cant', prod: 'c-desc', reparto: 'c-desc', falta: 'fal', solo: 'fal' }[m.tipo] || 'c-desc';
      var k = marcaKeyAprendida(d, m), info = datosMarca(d, m);
      return '<label class="marca-item' + (m.ign ? ' apagada' : '') +
        '" title="Marcar como no importante (se aplica a todas las diferencias iguales de la misma zona)">' +
        '<input type="checkbox" data-firma="' + esc(k) + '" data-tipo="' + esc(info.tipo) +
        '" data-a="' + esc(info.a) + '" data-b="' + esc(info.b) + '" data-donde="' + esc(info.donde) +
        '" data-vieja="' + esc(marcaKey(d, m)) + '" data-fila="' + esc(firma(d)) + '"' +
        (m.ign ? ' checked' : '') + '><span class="m ' + cls + '">' + esc(m.txt) + '</span></label>';
    }).join('') + (d.ign ? '<span class="m ign">no imp.</span>' : '') + casillaNoImportante(d);

    // Cruce manual de producto (como el cruce de establecimientos): guarda eq:prod y recompara.
    if (COMP && ctx) {
      var esFalta = d.izq && !d.der;
      var esSolo = !d.izq && d.der;
      var esDifProd = d.izq && d.der;
      if (esFalta || esSolo || esDifProd) {
        var izVal = d.izq && d.izq.producto ? d.izq.producto : '';
        var deVal = d.der && d.der.producto ? d.der.producto : '';
        var izOpts = (ctx.izqProds || []).slice();
        var deOpts = (ctx.derProds || []).slice();
        if (izVal && izOpts.indexOf(izVal) < 0) { izOpts.unshift(izVal); }
        if (deVal && deOpts.indexOf(deVal) < 0) { deOpts.unshift(deVal); }
        var kProdActual = (izVal && deVal) ? eqKey('prod', izVal, deVal) : '';
        var prodEqActual = !!(kProdActual && aprendidas[kProdActual]);
        html += '<details class="cruce-prod"><summary>Comparar con...</summary>' +
          '<div class="cruce-prod-box">' +
          '<select class="eq-prod-sel" data-lado="izq">' + opcionesProdHtml(izOpts, izVal) + '</select>' +
          '<span class="uni">?</span>' +
          '<select class="eq-prod-sel" data-lado="der">' + opcionesProdHtml(deOpts, deVal) + '</select>' +
          '<button type="button" class="eq-prod-aplicar">Aplicar</button>' +
          (prodEqActual ? '<label class="ignorar" style="margin-left:4px"><input type="checkbox" data-firma="' + esc(kProdActual) + '" data-tipo="Equiv. producto" data-a="' + esc(izVal) + '" data-b="' + esc(deVal) + '" data-donde="' + esc((ctx.nombre || '')) + '" checked><span>Quitar</span></label>' : '') +
          '</div></details>';
      }
    }

    html += '</div>';
    return html;
  }
  function renderDetalle() {
    var el = $('detalle');
    var p = PLANILLAS[SEL];
    if (!p) {
      // En la versión web el primer paso es traer el día: se ofrece ahí mismo.
      var enWeb = location.protocol !== 'file:' && $('btnTraerDia');
      el.innerHTML = '<div class="vacio"><strong>Todavía no hay planillas cargadas</strong>' +
        (enWeb
          ? '<p>Traé las planillas del día para empezar a comparar.</p><button type="button" class="btn-primario" data-accion="traer">Traer planillas del día</button>'
          : '<p>Elegí una fecha en el selector de arriba o usá <b>Cambiar fecha</b>.</p>') + '</div>';
      var bTraer = el.querySelector('[data-accion="traer"]');
      if (bTraer) { bTraer.addEventListener('click', abrirTraerDia); }
      return;
    }
    var filasBase = filasDe(SEL);
    var filas = filtroEst ? filasBase.filter(function (d) {
      // Los productos que sólo están en Odoo se mantienen siempre visibles,
      // aunque el establecimiento no coincida con el filtro.
      if (!d.izq && d.der) { return true; }
      return [d.izq, d.der].some(function (f) {
        return f && coincideFiltroEst(f.establecimiento || '', filtroEst);
      });
    }) : filasBase;
    var conteoEl = $('conteoEst'), limpiarEl = $('btnLimpiarEst');
    if (conteoEl) {
      conteoEl.textContent = filtroEst
        ? filas.length + ' / ' + filasBase.length + ' filas · Odoo sin filtrar'
        : (filasBase.length + ' filas del reparto');
    }
    if (limpiarEl) { limpiarEl.hidden = !filtroEst; }
    var dif = filas.filter(function (d) { return d.marcas.length && !d.ign; }).length;
    var pos = visibles.indexOf(p);
    var menus = (p.menus || []);
    var html = '<div class="cabecera"><div class="titulo-colegio"><h2>' + esc(p.reparto) + '</h2>' +
      '<span class="codigo">' + esc(p.hoja || p.reparto) + '</span>' +
      '<span class="estado ' + (dif ? 'dif' : 'ok') + '">' + (!COMP ? 'Sin comparar' : (dif ? dif + ' diferencias' : 'Sin diferencias')) + '</span></div>' +
      '<div class="navegacion"><button id="navPrev"' + (pos <= 0 ? ' disabled' : '') + ' aria-label="Reparto anterior">' + IC_ANT + '</button>' +
      '<span id="posicion">' + (pos + 1) + ' / ' + visibles.length + '</span>' +
      '<button id="navNext"' + (pos < 0 || pos >= visibles.length - 1 ? ' disabled' : '') + ' aria-label="Reparto siguiente">' + IC_SIG + '</button></div></div>';

    html += '<div class="chips-meta">' +
      '<span class="chip">Fecha: <b>' + esc(DATOS.fecha_txt || DATOS.fecha) + '</b></span>' +
      '<span class="chip">Filas: <b>' + (p.filas || []).length + '</b></span>' +
      '<span class="chip">Establecimientos: <b>' + new Set((p.filas || []).map(function (f) { return norm(f.establecimiento); })).size + '</b></span>' +
      '<span class="chip">Menús: <b>' + menus.length + '</b></span>' +
      (menus.length ? '<span class="chip suave">' + esc(menus.slice(0, 3).join(', ')) + (menus.length > 3 ? '…' : '') + '</span>' : '') +
      '</div>';

    if (!COMP) {
      html += '<div class="aviso">Cargá uno o varios archivos de Odoo con <b>Cargar archivos</b> para ver las diferencias. ' +
        'En Odoo el campo <b>extra</b> se compara con las <b>observaciones</b> del Excel.</div>';
    }

    html += htmlResumenCuposMunicipio(COMP ? COMP.filas : []);

    html += '<div class="columnas"><div>Excel · planilla ' + esc(p.reparto) + '</div><div></div><div>Odoo</div></div>';

    var grupos = {}, ordenGrupos = [];
    filas.forEach(function (d) {
      var filaRef = d.izq || d.der || {};
      var nombre = filaRef.establecimiento || '(sin establecimiento)';
      var repK = repartoKey(filaRef.reparto || p.reparto || '');
      var k = repK + '|' + estKeyFila(filaRef);
      if (!grupos[k]) { grupos[k] = { nombre: nombre, clave: k, filas: [], reparto: filaRef.reparto || p.reparto || '' }; ordenGrupos.push(k); }
      if (d.izq && d.izq.establecimiento) { grupos[k].nombre = d.izq.establecimiento; }
      grupos[k].filas.push(d);
    });
    ordenGrupos.sort(function (a, b) {
      var ga = grupos[a], gb = grupos[b];
      var na = norm(ga && ga.nombre || ''), nb = norm(gb && gb.nombre || '');
      var c = na.localeCompare(nb);
      if (c) { return c; }
      return a.localeCompare(b);
    });
    if (!ordenGrupos.length) {
      var estInput = $('filtroEstablecimiento');
      html += '<div class="vacio-bloque">' + (filtroEst
        ? 'Ningún establecimiento coincide con «' + esc(estInput ? estInput.value : filtroEst) + '» en este reparto.'
        : 'Esta planilla no tiene filas para mostrar.') + '</div>';
    }

    function marcarMenuIgnoradoFilas(grupo) {
      var ign = {};
      Object.keys(aprendidas || {}).forEach(function (k) {
        if (k.indexOf('apr:menucmp|') !== 0) { return; }
        var p = k.split('|');
        // apr:menucmp|tipo|num|hayIzq|hayDer|cuposIzq>cuposDer
        ign[norm((p[1] || '') + '|' + (p[2] || ''))] = true;
      });
      (grupo.filas || []).forEach(function (d) {
        var f = d.izq || d.der || {};
        var md = menuDatos(f.menu_corto || f.menu || '');
        var mk = norm((md.tipo || '') + '|' + (md.num || ''));
        d._menuIgn = !!ign[mk];
      });
    }
    aplicarMenuIgnoradas();
    function menuCmpHtml(grupo) {
      var cmpDifs = 0;
      function cuposTxt(cupos) {
        var vals = Object.keys(cupos || {}).map(function (v) { return Number(v); }).filter(function (v) { return isFinite(v); }).sort(function (a, b) { return a - b; });
        return vals.length ? vals.map(function (v) { return fmt(v); }).join(', ') : '—';
      }
      function cuposNormTxt(bucket) {
        return Object.keys(bucket.cupos || {}).map(function (v) {
          return cupoClaveSeparado({ cupo: v, menu: bucket.menu });
        }).sort().join('|');
      }
      function claveMenuCmp(menu) {
        var md = menuDatos(menu);
        return norm(md.tipo + '|' + (md.num || ''));
      }
      function agregarMenuCmp(buckets, menu, cupo) {
        var base = claveMenuCmp(menu);
        var k = base, i = 2;
        while (buckets[k] && !menuEquivalente(buckets[k].menu, menu)) { k = base + '#' + i; i++; }
        buckets[k] = buckets[k] || { menu: menu, tipo: menuDatos(menu).tipo, num: menuDatos(menu).num || '', n: 0, cupos: {} };
        buckets[k].n++;
        if (cupo != null && cupo !== '') { buckets[k].cupos[String(cupo)] = true; }
      }
      var izqMenus = {}, derMenus = {};
      grupo.filas.forEach(function (d) {
        if (d.izq && d.izq.menu) { agregarMenuCmp(izqMenus, d.izq.menu_corto || d.izq.menu, d.izq.cupo); }
        if (d.der && d.der.menu) { agregarMenuCmp(derMenus, d.der.menu, d.der.cupo); }
      });
      var izKeys = Object.keys(izqMenus), deKeys = Object.keys(derMenus);
      var usadosDe = {};
      var pares = [];
      izKeys.forEach(function (ik) {
        var iz = izqMenus[ik];
        var mejorDk = '', mejorPts = -1;
        deKeys.forEach(function (dk) {
          if (usadosDe[dk]) { return; }
          var de = derMenus[dk];
          var pts = 0;
          if (claveMenuCmp(iz.menu) === claveMenuCmp(de.menu)) { pts += 4; }
          if (menuEquivalente(iz.menu, de.menu)) { pts += 8; }
          if (norm(iz.menu) === norm(de.menu)) { pts += 2; }
          if (pts > mejorPts) { mejorPts = pts; mejorDk = dk; }
        });
        if (mejorDk && mejorPts > 0) { usadosDe[mejorDk] = true; pares.push({ iz: iz, de: derMenus[mejorDk] }); }
        else { pares.push({ iz: iz, de: null }); }
      });
      deKeys.forEach(function (dk) { if (!usadosDe[dk]) { pares.push({ iz: null, de: derMenus[dk] }); } });
      pares.sort(function (a, b) {
        var am = (a.iz || a.de || {}).menu || '', bm = (b.iz || b.de || {}).menu || '';
        return claveMenuCmp(am).localeCompare(claveMenuCmp(bm)) || norm(am).localeCompare(norm(bm));
      });
      if (!pares.length) { return ''; }
      grupo._menuIgn = grupo._menuIgn || {};
      var rows = pares.map(function (par) {
        var iz = par.iz, de = par.de;
        var eq = iz && de ? menuEquivalente(iz.menu, de.menu) : false;
        var cupoEq = iz && de && (cuposTxt(iz.cupos) === cuposTxt(de.cupos) || cuposNormTxt(iz) === cuposNormTxt(de));
        var dif = iz && de && (!eq || !cupoEq);
        var solo = !iz || !de;
        var puedeIgnorar = dif || solo;
        if (dif || solo) { cmpDifs++; }
        var kMenu = norm(menuDatos((iz || de || {}).menu || '').tipo + '|' + ((iz || de || {}).num || ''));
        var fkey = 'menucmp:' + (grupo.clave || estKey(grupo.nombre)) + '|' + kMenu;
        var estado = !iz ? '<span class="m fal">Solo Odoo</span>' : (!de ? '<span class="m fal">Solo Excel</span>' : (eq ? '<span class="m igual" title="Igual">' + IC_IGUAL + '</span>' : '<span class="m c-desc">Difiere</span>'));
        var zonaMenuCmp = zonaDeGrupo(grupo);
        var fkeyApr = 'apr:menucmp|' + zonaMenuCmp + '|' + norm(menuDatos((iz || de || {}).menu || '').tipo) + '|' + norm(String((iz || de || {}).num || '')) + '|' + (iz ? '1' : '0') + '|' + (de ? '1' : '0') + '|' + norm((iz ? cuposTxt(iz.cupos) : '')) + '>' + norm((de ? cuposTxt(de.cupos) : ''));
        var ign = !!(aprendidas[fkeyApr] || aprendidas[fkey]);
        if (ign) {
          var mRef = menuDatos((iz || de || {}).menu || '');
          grupo._menuIgn[norm((mRef.tipo || '') + '|' + (mRef.num || ''))] = true;
        }
        var casilla = puedeIgnorar ? '<label class="ignorar" title="Al ignorar este menú, también se ignoran las diferencias de sus productos"><input type="checkbox" data-firma="' + esc(fkeyApr) + '" data-tipo="Menu/Cupo" data-a="' + esc((iz ? iz.menu : '') + ' / ' + (iz ? cuposTxt(iz.cupos) : '—')) + '" data-b="' + esc((de ? de.menu : '') + ' / ' + (de ? cuposTxt(de.cupos) : '—')) + '" data-donde="' + esc(grupo.nombre) + '"' + (ign ? ' checked' : '') + '><span>' + (ign ? 'Ignorada' : 'Ignorar') + '</span></label>' : '';
        return '<div class="meta-fila' + (dif && !ign ? ' dif' : '') + (ign ? ' ign' : '') + '">' +
          '<span>' + esc(iz ? iz.menu : '—') + (iz && iz.num ? ' <span class="uni">(N° ' + esc(iz.num) + ')</span>' : '') + '</span>' +
          '<span class="mk">' + esc(iz ? cuposTxt(iz.cupos) : '—') + '</span>' +
          '<span class="mk">' + estado + '</span>' +
          '<span class="mk">' + esc(de ? cuposTxt(de.cupos) : '—') + '</span>' +
          '<span>' + esc(de ? de.menu : '—') + (de && de.num ? ' <span class="uni">(N° ' + esc(de.num) + ')</span>' : '') + '</span>' +
          '<span class="mk-casilla">' + casilla + '</span>' +
          '</div>';
      }).join('');
      var eqEst = "";
      {
        var izEst = "", deEst = "", repGrupo = "";
        grupo.filas.forEach(function(d){
          if(!izEst && d.izq && d.izq.establecimiento) izEst=d.izq.establecimiento;
          if(!deEst && d.der && d.der.establecimiento) deEst=d.der.establecimiento;
          if(!repGrupo) repGrupo = (d.izq ? d.izq.reparto : (d.der ? d.der.reparto : "")) || "";
        });
        var izOpts = {}, deOpts = {};
        function agregarOpt(map, nombre, cupo, menu) {
          if (!nombre) { return; }
          var cupoN = (cupo != null && cupo !== '' && !isNaN(Number(cupo))) ? String(Number(cupo)) : '';
          var k = norm(nombre) + '|' + cupoN;
          map[k] = map[k] || { nombre: nombre, cupo: cupoN, menus: {} };
          if (menu) { map[k].menus[norm(menuDatos(menu).tipo + '|' + (menuDatos(menu).num || ''))] = menu; }
        }
        (COMP ? COMP.filas : []).forEach(function(d){
          var r = (d.izq ? d.izq.reparto : (d.der ? d.der.reparto : "")) || "";
          if (repGrupo && repartoKey(r) !== repartoKey(repGrupo)) { return; }
          if (d.izq) { agregarOpt(izOpts, d.izq.establecimiento, d.izq.cupo, d.izq.menu_corto || d.izq.menu); }
          if (d.der) { agregarOpt(deOpts, d.der.establecimiento, d.der.cupo, d.der.menu); }
        });
        function optValue(o) { return JSON.stringify({ n: o.nombre, c: o.cupo || '' }); }
        function optFromValue(v) {
          try { var o = JSON.parse(v); return { n: o.n || '', c: o.c || '' }; } catch(e) { return { n: v || '', c: '' }; }
        }
        function infoOpt(o) {
          var menus = Object.keys(o.menus).length;
          var txt = o.nombre;
          if (o.cupo !== '') { txt += ' — cupo ' + fmt(Number(o.cupo)); }
          if (menus > 1) { txt += ' (' + menus + ' menús)'; }
          return txt;
        }
        function optsHtml(map, selNombre, selCupo, lado) {
          var vals = Object.keys(map).map(function(k){ return map[k]; }).sort(function(a,b){
            var c = norm(a.nombre).localeCompare(norm(b.nombre));
            if (c) { return c; }
            return (Number(a.cupo)||0) - (Number(b.cupo)||0);
          });
          var h = '<option value="">Seleccionar ' + lado + '...</option>';
          vals.forEach(function(o){
            var v = optValue(o);
            var selected = norm(o.nombre)===norm(selNombre||'') && String(o.cupo||'')===String(selCupo==null?'':selCupo);
            h += '<option value="' + esc(v) + '"' + (selected?' selected':'') + '>' + esc(infoOpt(o)) + '</option>';
          });
          return h;
        }
        var izCupoSel = '', deCupoSel = '';
        grupo.filas.forEach(function(d){ if(!izCupoSel && d.izq && norm(d.izq.establecimiento)===norm(izEst) && d.izq.cupo!=null) izCupoSel=String(Number(d.izq.cupo)); if(!deCupoSel && d.der && norm(d.der.establecimiento)===norm(deEst) && d.der.cupo!=null) deCupoSel=String(Number(d.der.cupo)); });
        var kEstActual = (izEst && deEst && (norm(izEst) !== norm(deEst) || izCupoSel !== deCupoSel)) ? eqKey("est", izEst, deEst, izCupoSel, deCupoSel) : "";
        var estEqActual = !!(kEstActual && aprendidas[kEstActual]);
        eqEst = '<div class="meta" style="padding:12px;border-bottom:1px solid var(--borde);display:flex;gap:8px;align-items:center;flex-wrap:wrap">' +
          '<span class="uni">Cruzar establecimientos</span>' +
          '<select class="eq-est-sel" data-lado="izq" style="max-width:420px">' + optsHtml(izOpts, izEst, izCupoSel, "Excel") + '</select>' +
          '<span class="uni eq-est">' + IC_CRUCE + '</span>' +
          '<select class="eq-est-sel" data-lado="der" style="max-width:420px">' + optsHtml(deOpts, deEst, deCupoSel, "Odoo") + '</select>' +
          '<button type="button" class="eq-est-aplicar">Aplicar cruce</button>' +
          (estEqActual ? '<label class="ignorar" style="margin-left:8px"><input type="checkbox" data-firma="' + esc(kEstActual) + '" data-tipo="Equiv. establecimiento" data-a="' + esc(izEst) + '" data-b="' + esc(deEst) + '" data-ca="' + esc(izCupoSel) + '" data-cb="' + esc(deCupoSel) + '" data-donde="' + esc(grupo.nombre) + '" checked><span>Quitar este cruce</span></label>' : '') +
          '<span class="uni" style="width:100%">Elegí Excel y Odoo por establecimiento+cupo; se guarda y recompara. También podés corregir un cruce ya aplicado.</span>' +
          '</div>';
      }
      return '<details class="menu-cmp" open><summary>Comparación de menús · ' + esc(grupo.nombre) + '</summary>' + eqEst +
        '<div class="meta"><div class="meta-fila cab menu-cmp-cab"><span>Menú Excel</span><span class="mk">Cupo Excel</span><span class="mk">Estado</span><span class="mk">Cupo Odoo</span><span>Menú Odoo</span><span class="mk-casilla">Ignorar</span></div>' +
        rows + '</div></details>';
    }

    ordenGrupos.forEach(function (k) {
      var g = grupos[k];
      var titulo = g.nombre;
      var refFila = g.filas[0] && (g.filas[0].izq || g.filas[0].der);
      var repRef = (g.reparto || (refFila && refFila.reparto) || p.reparto || '').toString().trim();
      if (repRef) { titulo += ' · ' + repRef; }
      if (esEstablecimientoSeparado(refFila)) {
        var cupoRef = refFila.cupo == null || refFila.cupo === '' ? '' : ' · cupo ' + fmt(refFila.cupo);
        titulo += ' · ' + familiaMenuSeparado(refFila) + cupoRef;
      }
      html += '<h3 class="bloque">' + esc(titulo) + '</h3>';
      html += menuCmpHtml(g);
      var porMenu = {}, ordenMenu = [];
      // listas de productos del grupo para el cruce manual producto?producto
      var izqProdsG = [], derProdsG = [], _ipg = {}, _dpg = {};
      g.filas.forEach(function (dd) {
        if (dd.izq && dd.izq.producto) { var kn = norm(dd.izq.producto); if (kn && !_ipg[kn]) { _ipg[kn] = true; izqProdsG.push(dd.izq.producto); } }
        if (dd.der && dd.der.producto) { var kn2 = norm(dd.der.producto); if (kn2 && !_dpg[kn2]) { _dpg[kn2] = true; derProdsG.push(dd.der.producto); } }
      });
      izqProdsG.sort(function(a,b){return norm(a).localeCompare(norm(b));});
      derProdsG.sort(function(a,b){return norm(a).localeCompare(norm(b));});
      g._izqProds = izqProdsG; g._derProds = derProdsG;
      g.filas.forEach(function (d) {
        var f = d.izq || d.der || {};
        var md = menuDatos(f.menu_corto || f.menu || '');
        var mk = norm((md.tipo || '') + '|' + (md.num || ''));
        if (!mk || mk === '|') { mk = 'sinmenu|' + norm(f.menu_corto || f.menu || 'Sin menu'); }
        if (!porMenu[mk]) {
          porMenu[mk] = { nombre: f.menu_corto || f.menu || 'Sin menu', filas: [] };
          ordenMenu.push(mk);
        }
        porMenu[mk].filas.push(d);
      });
      ordenMenu.forEach(function (mk) {
        var gm = porMenu[mk];
        var menuIgn = !!(g._menuIgn && g._menuIgn[mk]);
        html += '<div class="subbloque-menu"><div class="subbloque-tit">Menú: ' + esc(gm.nombre) + (menuIgn ? ' <span class="uni">(ignorado por menú)</span>' : '') + '</div>';
        html += '<div class="tabla">';
        gm.filas.forEach(function (d) {
          var ignFila = d.ign || menuIgn;
        var marcasVis = (d.marcas || []).map(function (m) { return menuIgn ? { tipo: m.tipo, txt: m.txt, ign: true } : m; });
        var dVis = menuIgn ? { izq: d.izq, der: d.der, ign: ignFila, marcas: marcasVis } : d;
        var hayDif = !ignFila && (d.marcas || []).some(function (m) { return !m.ign && m.tipo !== 'falta'; });
        var ctxProd = { nombre: g.nombre, izqProds: (g._izqProds||[]), derProds: (g._derProds||[]) };
        html += '<div class="fila' + (hayDif ? ' con-dif' : '') + (ignFila ? ' ignorada' : '') + '">' +
          celda(dVis, 'izq') + marcasHtml(dVis, ctxProd) + celda(dVis, 'der') + '</div>';
        });
        html += '</div></div>';
      });
    });

    // totales por producto (sólo cuando hay comparación)
    if (COMP) {
      var tot = {};
      filas.forEach(function (d) {
        [['izq', 'e'], ['der', 'o']].forEach(function (par) {
          var f = d[par[0]];
          if (!f || !f.producto) { return; }
          var k = norm(f.producto) + '|' + uni(f.unidad);
          tot[k] = tot[k] || { nombre: f.producto, unidad: f.unidad, e: 0, o: 0 };
          tot[k][par[1]] += f.cantidad || 0;
        });
      });
      var claves = Object.keys(tot).sort();
      if (claves.length) {
        html += '<h3 class="bloque">Totales por producto</h3><div class="meta">' +
          '<div class="meta-fila cab"><span>Producto</span><span>Excel</span><span></span><span>Odoo</span><span class="mk-casilla"></span></div>';
        claves.forEach(function (k) {
          var t = tot[k], diff = !cantIgual(t.e, t.o);
          html += '<div class="meta-fila' + (diff ? ' dif' : '') + '"><span>' + esc(t.nombre) + ' <span class="uni">(' + esc(t.unidad) + ')</span></span>' +
            '<span>' + esc(fmt(t.e)) + '</span><span class="mk">' + (diff ? '≠' : '=') + '</span><span>' + esc(fmt(t.o)) + '</span><span></span></div>';
        });
        html += '</div>';
      }
    }

    // Todos los productos de ambos archivos, sin ocultar nada.
    var odooTodos = COMP ? (COMP.filas || []).filter(function (d) { return !!d.der; }) : [];
    var excelTodos = filasExcelPlanillas(DATOS);
    if (excelTodos.length || odooTodos.length) {
      html += '<details id="productosOdoo" open><summary>Todos los productos · Excel (' + excelTodos.length + ') / Odoo (' + odooTodos.length + ')</summary>';
      html += '<p class="uni" style="margin:6px 0 8px">Se muestran <b>todos</b> los productos cargados. El estado indica si la app los emparejó automáticamente; podés usarlo como guía y marcar diferencias manualmente.</p>';
      html += '<div class="po-tabs">';
      html += '<details open><summary>Excel (' + excelTodos.length + ')</summary><div id="productosOdooLista"><div class="po-fila cab"><span>Reparto</span><span>Establecimiento</span><span>Producto</span><span>Cantidad</span><span>Menú / Obs.</span></div>';
      excelTodos.forEach(function (f) {
        html += '<div class="po-fila"><span>' + esc(f.reparto || '—') + '</span><span>' + esc(f.establecimiento || '—') + '</span><span>' + esc(f.producto || '—') + '</span><span>' + esc(fmt(f.cantidad)) + (f.unidad ? ' ' + esc(f.unidad) : '') + '</span><span>' + esc(f.menu_corto || f.menu || '') + (f.extra ? ' · Extra: ' + esc(f.extra) : '') + '</span></div>';
      });
      html += '</div></details>';
      html += '<details open><summary>Odoo (' + odooTodos.length + ')</summary><div id="productosOdooLista"><div class="po-fila cab"><span>Reparto</span><span>Establecimiento</span><span>Producto</span><span>Cantidad</span><span>Menú / Extra</span><span>Estado</span><span>Equivalencia</span></div>';
      odooTodos.forEach(function (d) {
        var o = d.der;
        var estado = d.izq ? (d.marcas && d.marcas.length ? 'Emparejado: ' + d.marcas.map(function(m){return m.txt;}).join(', ') : 'Emparejado OK') : 'Sin emparejar en Excel';
        var eqHtml = '—';
        if (d.izq && d.der) {
          var prodEq = esEquivalente('prod', d.izq.producto, d.der.producto);
          var menuEq = esEquivalente('menu', d.izq.menu_corto || d.izq.menu, d.der.menu);
          var puedeProd = norm(d.izq.producto) !== norm(d.der.producto);
          var puedeMenu = norm(d.izq.menu_corto || d.izq.menu) !== norm(d.der.menu);
          eqHtml = '';
          if (puedeProd) {
            var kProd = eqKey('prod', d.izq.producto, d.der.producto);
            eqHtml += '<label class="ignorar" title="Marcar estos productos como equivalentes (aplica globalmente)"><input type="checkbox" data-firma="' + esc(kProd) + '" data-tipo="Equiv. producto" data-a="' + esc(d.izq.producto || '') + '" data-b="' + esc(d.der.producto || '') + '" data-donde="' + esc((d.izq.establecimiento||d.der.establecimiento||'') + ' · ' + (d.izq.reparto||d.der.reparto||'')) + '"' + (prodEq ? ' checked' : '') + '><span>' + (prodEq ? 'Prod.=' : 'Prod.=') + '</span></label> ';
          }
          if (puedeMenu) {
            var kMenu = eqKey('menu', d.izq.menu_corto || d.izq.menu, d.der.menu);
            eqHtml += '<label class="ignorar" title="Marcar estos menús como equivalentes (aplica globalmente)"><input type="checkbox" data-firma="' + esc(kMenu) + '" data-tipo="Equiv. menú" data-a="' + esc(d.izq.menu_corto || d.izq.menu || '') + '" data-b="' + esc(d.der.menu || '') + '" data-donde="' + esc((d.izq.establecimiento||d.der.establecimiento||'') + ' · ' + (d.izq.reparto||d.der.reparto||'')) + '"' + (menuEq ? ' checked' : '') + '><span>' + (menuEq ? 'Menú=' : 'Menú=') + '</span></label>';
          }
          if (!eqHtml) { eqHtml = '—'; }
        }
        html += '<div class="po-fila"><span>' + esc(o.reparto || '—') + (o.reparto_num ? ' (' + esc(o.reparto_num) + ')' : '') + (o.municipio ? '<br><span class="uni">' + esc(o.municipio) + '</span>' : '') + '</span><span>' + esc(o.establecimiento || '—') + '</span><span>' + esc(o.producto || '—') + '</span><span>' + esc(fmt(o.cantidad)) + (o.unidad ? ' ' + esc(o.unidad) : '') + (o.cantidadEq != null ? '<br><span class="uni">Eq: ' + esc(fmt(o.cantidadEq)) + ' UN</span>' : '') + '</span><span>' + esc(o.menu || '') + (o.extra ? ' · Extra: ' + esc(o.extra) : '') + (o.hoja ? ' · ' + esc(o.hoja) : '') + '</span><span>' + esc(estado) + '</span><span>' + eqHtml + '</span></div>';
      });
      html += '</div></details></div></details>';
    }
    el.innerHTML = html;
    var prev = $('navPrev'), next = $('navNext');
    if (prev) { prev.addEventListener('click', function () { mover(-1); }); }
    if (next) { next.addEventListener('click', function () { mover(1); }); }
    Array.prototype.forEach.call(el.querySelectorAll('.eq-est-aplicar'), function (btn) {
      btn.addEventListener('click', function () {
        var wrap = btn.parentNode;
        var sels = wrap.querySelectorAll('select.eq-est-sel');
        var izV = '', deV = '';
        Array.prototype.forEach.call(sels, function (s) { if (s.getAttribute('data-lado')==='izq') izV = s.value; if (s.getAttribute('data-lado')==='der') deV = s.value; });
        if (!izV || !deV) { alert('Eleg? un establecimiento de Excel y uno de Odoo.'); return; }
        function parseOpt(v){ try { var o=JSON.parse(v); return {n:o.n||'', c:o.c||''}; } catch(e){ return {n:v||'', c:''}; } }
        var izO = parseOpt(izV), deO = parseOpt(deV);
        var iz = izO.n, de = deO.n, izC = izO.c, deC = deO.c;
        if (norm(iz) === norm(de) && String(izC) === String(deC)) { alert('La opci?n elegida ya es el mismo establecimiento/cupo.'); return; }
        var k = eqKey('est', iz, de, izC, deC);
        // Limpiar cruces conflictivos del mismo par establecimiento+cupo.
        Object.keys(aprendidas).forEach(function(kk){
          if (kk.indexOf('eq:est|') !== 0 || !aprendidas[kk] || !aprendidas[kk]._cupos) { return; }
          var A = aprendidas[kk];
          if (norm(A.a)===norm(iz) && norm(A.b)===norm(de) && (String(A.ca||'')===String(izC||'') || String(A.cb||'')===String(deC||''))) { delete aprendidas[kk]; }
          if (norm(A.a)===norm(de) && norm(A.b)===norm(iz) && (String(A.ca||'')===String(deC||'') || String(A.cb||'')===String(izC||''))) { delete aprendidas[kk]; }
        });
        aprendidas[k] = { tipo: 'Equiv. establecimiento', a: iz, b: de, ca: izC, cb: deC, _cupos: !!(izC||deC), donde: 'Cruce manual', cuando: hoy() };
        guardarAprendidas();
        var datos = JSON.parse(JSON.stringify(DATOS));
        var odooFilas = COMP ? COMP.filas.filter(function(d){return d.der;}).map(function(d){return d.der;}) : [];
        var nombreOdoo = COMP ? COMP.nombreOdoo : '';
        delete datos.comparacion;
        datos.comparacion = comparar(datos, odooFilas, nombreOdoo);
        aplicarDatos(datos, 'Cruce aplicado: ' + iz + (izC?' (cupo '+izC+')':'') + ' ? ' + de + (deC?' (cupo '+deC+')':''));
      });
    });
    Array.prototype.forEach.call(el.querySelectorAll('.eq-prod-aplicar'), function (btn) {
      btn.addEventListener('click', function () {
        var wrap = btn.parentNode;
        var sels = wrap.querySelectorAll('select.eq-prod-sel');
        var iz = '', de = '';
        Array.prototype.forEach.call(sels, function (s) { if (s.getAttribute('data-lado')==='izq') iz = s.value; if (s.getAttribute('data-lado')==='der') de = s.value; });
        if (!iz || !de) { alert('Eleg? un producto de Excel y uno de Odoo.'); return; }
        if (norm(iz) === norm(de)) { alert('Ese cruce ya es el mismo producto.'); return; }
        var k = eqKey('prod', iz, de);
        aprendidas[k] = { tipo: 'Equiv. producto', a: iz, b: de, donde: 'Cruce manual producto', cuando: hoy() };
        guardarAprendidas();
        var datos = JSON.parse(JSON.stringify(DATOS));
        var odooFilas = COMP ? COMP.filas.filter(function(d){return d.der;}).map(function(d){return d.der;}) : [];
        var nombreOdoo = COMP ? COMP.nombreOdoo : '';
        delete datos.comparacion;
        datos.comparacion = comparar(datos, odooFilas, nombreOdoo);
        aplicarDatos(datos, 'Cruce de producto aplicado: ' + iz + ' ? ' + de);
      });
    });
    Array.prototype.forEach.call(el.querySelectorAll('input[data-firma]'), function (inp) {
      inp.addEventListener('change', function () {
        var f = inp.getAttribute('data-firma');
        var multi = inp.getAttribute('data-multi') === '1';
        var claves = multi ? f.split('||').filter(Boolean) : [f];
        if (inp.checked) {
          var ca = inp.getAttribute('data-ca') || '', cb = inp.getAttribute('data-cb') || '';
          claves.forEach(function (k) {
            aprendidas[k] = {
              tipo: inp.getAttribute('data-tipo') || 'Diferencia',
              a: inp.getAttribute('data-a') || '',
              b: inp.getAttribute('data-b') || '',
              donde: inp.getAttribute('data-donde') || '',
              cuando: hoy()
            };
            if (ca || cb) { aprendidas[k].ca = ca; aprendidas[k].cb = cb; aprendidas[k]._cupos = true; }
          });
        } else {
          claves.forEach(function (k) { delete aprendidas[k]; });
          var vieja = inp.getAttribute('data-vieja'), fila = inp.getAttribute('data-fila');
          if (vieja) { delete aprendidas[vieja]; }
          // Si estaba marcada la fila entera, se saca esa regla y las demas diferencias
          // de la fila quedan marcadas una por una: solo se destilda la que se toco.
          if (!multi && fila && aprendidas[fila]) {
            var regla = aprendidas[fila];
            delete aprendidas[fila];
            (COMP ? COMP.filas : []).forEach(function (d) {
              if (firma(d) !== fila) { return; }
              (d.marcas || []).forEach(function (m) {
                var k = marcaKey(d, m);
                if (k !== vieja && k !== f) { aprendidas[k] = { tipo: m.txt, a: regla.a || '', b: regla.b || '', donde: regla.donde || '', cuando: regla.cuando || hoy() }; }
              });
            });
          }
        }
        // Equivalencias cambian el emparejado: recomparar con las reglas actuales.
        if (/^eq:/.test(f)) {
          var datos = JSON.parse(JSON.stringify(DATOS));
          var odooFilas = COMP ? COMP.filas.filter(function(d){return d.der;}).map(function(d){return d.der;}) : [];
          var nombreOdoo = COMP ? COMP.nombreOdoo : '';
          delete datos.comparacion;
          var comp = comparar(datos, odooFilas, nombreOdoo);
          datos.comparacion = comp;
          aplicarDatos(datos, 'Equivalencia aplicada. Se recalculo la comparacion.');
          return;
        }
        // Aplicar la regla a TODAS las filas/comparaciones iguales, no solo la actual.
        reaplicarAprendidas();
        guardarAprendidas();
        refrescar();
        if (!aprendidas.hidden) { renderAprendidas(); }
      });
    });
  }
  function mover(delta) {
    var i = visibles.indexOf(PLANILLAS[SEL]);
    var n = i + delta;
    if (n < 0 || n >= visibles.length) { return; }
    SEL = visibles[n]._i; renderLista(); renderDetalle();
  }

  // ---------- paneles y acciones ----------
  function mostrar(id) {
    ['pedir', 'traerDia', 'carga', 'actualizar', 'aprendidas'].forEach(function (x) {
      var el = $(x); if (el) { el.hidden = x !== id; }
    });
  }
  function estado(id, txt, error) {
    var el = $(id); if (!el) { return; }
    el.textContent = txt; el.className = error ? 'error' : '';
  }
  function descargar(nombre, contenido, tipo) {
    var blob = new Blob([contenido], { type: tipo || 'text/plain;charset=utf-8' });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = nombre;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }
  // ---------- extracción local del Excel (sin chat, sin macro) ----------
  var excelAutoIntentado = false;
  function estadoExcel(txt, error) { estado('pedidoEstado', txt, error); }

  function llenarFechas() {
    var opciones = Object.keys(TODAS).sort().map(function (iso) {
      return { value: iso, texto: (TODAS[iso] && TODAS[iso].fecha_txt) || iso };
    });
    var E = window.ExtractorPlanillas;
    if (E && E.listo()) {
      E.fechas().forEach(function (f) {
        var iso = E._fechaIso(f);
        if (!TODAS[iso]) { opciones.push({ value: iso, texto: f + ' (del Excel)' }); }
      });
    }
    // En la web con servidor las fechas se traen con el botón: no se ofrece leer el Excel.
    if (!document.documentElement.hasAttribute('data-servidor')) {
      opciones.push({ value: '__excel__', texto: 'Otra fecha (leer el Excel)…' });
    } else if (!opciones.length) {
      opciones.push({ value: '', texto: 'Todavía sin planillas' });
    }
    ['selFechas', 'selFechaRapida'].forEach(function (id) {
      var sel = $(id);
      if (!sel) { return; }
      var actual = sel.value;
      sel.innerHTML = '';
      opciones.forEach(function (o) {
        var op = document.createElement('option');
        op.value = o.value; op.textContent = o.texto; sel.appendChild(op);
      });
      var encontrada = opciones.some(function (o) { return o.value === actual; });
      sel.value = encontrada ? actual : ((DATOS && DATOS.fecha) || opciones[opciones.length - 1].value);
    });
  }

  function alCambiarFecha(v) {
    if (!v) { return; }
    if (v === '__excel__') {
      $('inFecha').value = DATOS && DATOS.fecha ? DATOS.fecha : hoy();
      mostrar('pedir'); autoCargarExcel();
      estadoExcel('Elegí la fecha a traer y clic en Traer del Excel.');
      return;
    }
    $('inFecha').value = v;
    cargarFechaEmbedida(v);
  }

  function prepararCargaOdoo() {
    archivosOdoo = []; archivoJson = null;
    var ji = $('inJson'), nj = $('nomJson');
    if (ji) { ji.value = ''; }
    if (nj) { nj.textContent = 'Ya cargadas automáticamente para la fecha elegida'; }
    var inp = $('inOdoo'), nom = $('nomOdoo'), dz = $('dzOdoo'), btn = $('btnComparar'), lista = $('listaOdoo');
    if (inp) { inp.value = ''; }
    if (nom) { nom.textContent = 'Arrastrá uno o varios archivos o hacé clic para elegirlos'; }
    if (dz) { dz.classList.remove('con-archivo'); }
    if (lista) { lista.textContent = ''; }
    archivosOdoo = [];
    if (btn) { btn.disabled = true; }
    var fechaEl = $('cargaFecha');
    if (fechaEl) { fechaEl.textContent = DATOS && DATOS.fecha_txt ? DATOS.fecha_txt : ''; }
    estado('cargaEstado', 'Planillas listas. Cargá uno o varios archivos de Odoo.');
    mostrar('carga');
  }

  function cargarFechaEmbedida(iso) {
    var d = TODAS[iso];
    if (!d) { estadoExcel('No hay planillas disponibles para ' + iso + '.', true); return; }
    var copia = JSON.parse(JSON.stringify(d));
    var r = copia.resumen || {};
    $('pedidoTexto').value = 'Planillas disponibles en la app — sin chat, sin archivos\n' +
      'Fecha: ' + copia.fecha_txt + '\nExcel: ' + copia.excel + '\n' +
      'Planillas: ' + r.planillas + '\nEstablecimientos: ' + r.establecimientos + '\nFilas: ' + r.filas + '\n\n' +
      'En Odoo el campo "extra" equivale a las observaciones del Excel.';
    $('btnDescargarJson').disabled = false;
    aplicarDatos(copia, 'Planillas del ' + copia.fecha_txt + ' listas: ' + r.planillas +
      ' planillas y ' + r.filas + ' filas. Sin chat y sin cargar archivos.');
    // Si el día se trajo con "Traer planillas del día", Odoo ya está: se compara solo.
    if (compararConOdooDirecto(iso)) { mostrar(null); return; }
    prepararCargaOdoo();
  }

  // ---------- Traer planillas del día (base de pedidos + Odoo, sin archivos) ----------
  // El servidor web lee los pedidos de la base (misma consulta que BASE DE
  // INFORMES) y la matriz "Lista de Productos" de cada ola de Odoo. Acá sólo
  // se guardan por fecha y se comparan con el mismo motor que usa el PDF.
  var ODOO_DIRECTO = {};

  function fechaTxtIso(iso) {
    var p = String(iso || '').split('-');
    return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : String(iso || '');
  }
  function fechasRango(desde, hasta) {
    var out = [], a = new Date(desde + 'T12:00:00'), b = new Date(hasta + 'T12:00:00');
    if (isNaN(a.getTime()) || isNaN(b.getTime()) || b < a) { return out; }
    for (var d = a; d <= b && out.length < 31; d = new Date(d.getTime() + 86400000)) {
      out.push(d.getFullYear() + '-' + dos(d.getMonth() + 1) + '-' + dos(d.getDate()));
    }
    return out;
  }
  function datosSinExcel(iso) {
    return {
      titulo: 'Planillas Excel vs Odoo', tipo: 'excel', fecha: iso, fecha_txt: fechaTxtIso(iso),
      generado: '', excel: '(sin pedidos para esta fecha)',
      filtros: { razon_social: '(Todas)', tipo_menu: '(Todas)', agrupador: '(Todas)' },
      razones_sociales: [], resumen: { planillas: 0, establecimientos: 0, filas: 0, menus: [] },
      planillas: []
    };
  }
  function compararConOdooDirecto(iso) {
    var o = ODOO_DIRECTO[iso];
    if (!o || !o.grilla || !o.grilla.length || !DATOS || DATOS.fecha !== iso) { return false; }
    var datos = JSON.parse(JSON.stringify(DATOS));
    delete datos.comparacion;
    var filas = aplanarGrillaPdf(o.grilla);
    var nombre = 'Odoo directo (' + o.olas_con_datos + ' olas)';
    var comp = comparar(datos, filas, nombre);
    comp.wave = iso;
    comp.archivosOdoo = [nombre];
    comp.hojasOmitidas = [];
    datos.comparacion = comp;
    aplicarDatos(datos, 'Comparación lista. Odoo: ' + filas.length + ' filas de ' +
      o.olas_con_datos + ' olas · WAVE ' + iso + '.');
    return true;
  }
  function abrirTraerDia() {
    var d = $('inTraerDesde'), h = $('inTraerHasta');
    if (d && !d.value) { d.value = hoy(); }
    if (h && !h.value) { h.value = d.value; }
    mostrar('traerDia');
  }
  async function traerPlanillasDia() {
    var desde = $('inTraerDesde').value, hasta = $('inTraerHasta').value || desde;
    var btn = $('btnTraerRango');
    if (location.protocol === 'file:') {
      estado('traerEstado', 'Este botón funciona en la versión web del comparador (no en el archivo abierto desde la PC).', true);
      return;
    }
    var fechas = fechasRango(desde, hasta);
    if (!fechas.length) { estado('traerEstado', 'Revisá las fechas: "Desde" no puede ser posterior a "Hasta".', true); return; }
    btn.disabled = true;
    btn.setAttribute('aria-busy', 'true');
    var traidas = [], avisos = [];
    try {
      for (var i = 0; i < fechas.length; i++) {
        var iso = fechas[i], txt = fechaTxtIso(iso);
        estado('traerEstado', 'Trayendo ' + txt + ' (' + (i + 1) + '/' + fechas.length + ')…');
        var resp = await fetch('api/traer?fecha=' + iso, { cache: 'no-store' });
        var j = null;
        try { j = await resp.json(); } catch (e) { j = null; }
        if (!resp.ok || !j) { throw new Error((j && j.error) || ('El servidor respondió ' + resp.status + '.')); }
        var tieneOdoo = !!(j.odoo && j.odoo.grilla && j.odoo.grilla.length);
        if (!j.excel && !tieneOdoo) { avisos.push(txt + ': sin planillas.'); continue; }
        TODAS[iso] = j.excel || datosSinExcel(iso);
        if (tieneOdoo) { ODOO_DIRECTO[iso] = j.odoo; } else { delete ODOO_DIRECTO[iso]; }
        (j.avisos || []).forEach(function (a) { avisos.push(txt + ': ' + a); });
        traidas.push(iso);
      }
    } catch (e) {
      estado('traerEstado', 'Error: ' + (e && e.message ? e.message : e), true);
      btn.disabled = false;
      btn.removeAttribute('aria-busy');
      if (!traidas.length) { return; }
      avisos.push('Se cortó antes de terminar: ' + (e && e.message ? e.message : e));
    }
    btn.disabled = false;
    btn.removeAttribute('aria-busy');
    if (!traidas.length) {
      estado('traerEstado', 'No hay planillas en ese rango.' + (avisos.length ? '\n' + avisos.join('\n') : ''), true);
      return;
    }
    llenarFechas();
    ['selFechas', 'selFechaRapida'].forEach(function (id) { var s = $(id); if (s) { s.value = traidas[0]; } });
    $('inFecha').value = traidas[0];
    cargarFechaEmbedida(traidas[0]);
    mostrar('traerDia');
    var resumen = traidas.length === 1
      ? 'Listo: planillas del ' + fechaTxtIso(traidas[0]) + ' traídas' + (ODOO_DIRECTO[traidas[0]] ? ' y comparadas con Odoo.' : '.')
      : 'Listo: ' + traidas.length + ' días traídos (' + traidas.map(fechaTxtIso).join(', ') +
        '). Se muestra el ' + fechaTxtIso(traidas[0]) + '; los demás se eligen en el selector Fecha.';
    estado('traerEstado', resumen + (avisos.length ? '\n' + avisos.join('\n') : ''), false);
    // Vista completa: el encabezado se esconde y vuelve al acercar el mouse al borde de arriba.
    document.body.classList.remove('cab-abierta');
    document.body.classList.add('inmersivo');
    if (!avisos.length) { mostrar(null); }
  }

  function cargarExcelBuffer(buf, nombre) {
    var filas = window.ExtractorPlanillas.cargar(buf, nombre);
    var fechas = window.ExtractorPlanillas.fechas();
    llenarFechas();
    if (fechas.length) { $('inFecha').value = window.ExtractorPlanillas._fechaIso(fechas[fechas.length - 1]); }
    estadoExcel('Excel listo: ' + nombre + ' — ' + filas + ' filas útiles, ' + fechas.length +
      ' fechas disponibles. Elegí la fecha y traé las planillas.');
  }

  function leerArchivoExcel(file) {
    if (!file) { return; }
    estadoExcel('Leyendo ' + file.name + '…');
    file.arrayBuffer().then(function (buf) {
      cargarExcelBuffer(buf, file.name);
    }).catch(function (e) {
      estadoExcel('No se pudo leer el Excel: ' + (e && e.message ? e.message : e), true);
    });
  }

  function metaDesdeDatos(datos) {
    var meta = {};
    (datos && datos.planillas || []).forEach(function (p) {
      (p.filas || []).forEach(function (f) {
        var iso = datos.fecha || p.fecha || '';
        var key = [iso, norm(f.establecimiento), f.cupo].join('||');
        if (!meta[key]) { meta[key] = f; }
      });
    });
    return meta;
  }

  function aplicarDiarioEnApp(diario, nombre) {
    var dest = JSON.parse(JSON.stringify(DATOS));
    var cubiertos = {};
    Object.keys(diario.porReparto).forEach(function (r) { cubiertos[norm(r)] = true; });
    var planes = [];
    (dest.planillas || []).forEach(function (p) {
      var filas = (p.filas || []).filter(function (f) {
        return f.azucar_semanal || !cubiertos[norm(p.reparto)];
      });
      planes.push(Object.assign({}, p, { filas: filas, totales: totalesDe(filas) }));
    });
    Object.keys(diario.porReparto).forEach(function (rep) {
      var p = planes.filter(function (x) { return norm(x.reparto) === norm(rep); })[0];
      if (!p) {
        p = { reparto: rep, hoja: /^R/.test(rep) ? rep : 'R ' + rep,
              fecha: diario.fecha, menus: [], filas: [], totales: {} };
        planes.push(p);
      }
      p.fecha = diario.fecha;
      p.filas = diario.porReparto[rep].slice();
      p.totales = totalesDe(p.filas);
    });
    var ests = {}, menus = {}, total = 0;
    planes.forEach(function (p) {
      p.filas.forEach(function (f) {
        ests[norm(f.establecimiento)] = 1;
        if (f.menu) { menus[f.menu] = 1; }
      });
      total += p.filas.length;
    });
    var ahora = new Date();
    function dos(n) { return (n < 10 ? '0' : '') + n; }
    dest.fecha = diario.fechaIso;
    dest.fecha_txt = diario.fecha;
    dest.excel = nombre + ' (DIARIO)';
    dest.origen = 'Actualizado desde la hoja DIARIO';
    dest.generado = dos(ahora.getDate()) + '/' + dos(ahora.getMonth() + 1) + '/' + ahora.getFullYear() +
      ' ' + dos(ahora.getHours()) + ':' + dos(ahora.getMinutes());
    dest.planillas = planes;
    dest.resumen = {
      planillas: planes.length,
      establecimientos: Object.keys(ests).length,
      filas: total,
      menus: Object.keys(menus).sort()
    };
    TODAS[diario.fechaIso] = dest;
    aplicarDatos(dest, 'DIARIO actualizado: ' + diario.filas + ' filas de ' + diario.fecha +
      ' (' + diario.repartoFiltro + ').');
    prepararCargaOdoo();
  }

  function totalesDe(filas) {
    var totales = {};
    (filas || []).forEach(function (f) {
      if (f.cantidad === null || f.cantidad === undefined) { return; }
      if (!totales[f.producto]) { totales[f.producto] = {}; }
      totales[f.producto][f.unidad] = (totales[f.producto][f.unidad] || 0) + f.cantidad;
    });
    return totales;
  }

  function leerAbmParaDiario(file) {
    if (!file) { return; }
    estadoExcel('Leyendo DIARIO de ' + file.name + '…');
    file.arrayBuffer().then(function (buf) {
      var diario = window.ExtractorPlanillas.cargarDiario(buf, file.name, metaDesdeDatos(DATOS));
      aplicarDiarioEnApp(diario, file.name);
    }).catch(function (e) {
      estadoExcel('No se pudo actualizar desde DIARIO: ' + (e && e.message ? e.message : e), true);
    });
  }

  function autoCargarExcel() {
    if (excelAutoIntentado) { return; }
    excelAutoIntentado = true;
    if (!window.ExtractorPlanillas || !window.fetch) {
      estadoExcel('Elegí la copia datos/ABM_Pedidos.xlsm para traer las planillas.');
      return;
    }
    estadoExcel('Buscando el Excel automáticamente…');
    fetch('../datos/ABM_Pedidos.xlsm').then(function (r) {
      if (!r.ok) { throw new Error('HTTP ' + r.status); }
      return r.arrayBuffer();
    }).then(function (buf) {
      cargarExcelBuffer(buf, 'ABM_Pedidos.xlsm');
    }).catch(function () {
      estadoExcel('No pude leer el Excel automáticamente. Elegí datos/ABM_Pedidos.xlsm arriba.');
    });
  }

  function aplicarDatos(datos, mensaje) {
    DATOS = datos;
    mapaRepartoExcel = null;
    setEstRepExcel = null;
    candidatosRepartoExcel = null;
    COMP = DATOS.comparacion || null;
    PLANILLAS = DATOS.planillas || [];
    PLANILLAS.forEach(function (p, i) { p._i = i; });
    FILAS_EXCEL = COMP ? [] : filasExcelPlanillas(DATOS);
    SEL = 0; busqueda = ''; filtro = 'todas'; filtroEst = '';
    var buscarEl = $('buscar'), filtroEl = $('filtro'), estEl = $('filtroEstablecimiento'), limpiarEl = $('btnLimpiarEst');
    if (buscarEl) { buscarEl.value = ''; }
    if (filtroEl) { filtroEl.value = 'todas'; }
    if (estEl) { estEl.value = ''; }
    if (limpiarEl) { limpiarEl.hidden = true; }
    var datosEl = $('datos');
    if (datosEl) { datosEl.textContent = JSON.stringify(DATOS); }
    actualizarSubtitulo();
    llenarFiltrosPedido();
    llenarFechas();
    actualizarChips();
    refrescar();
    if (mensaje) { estadoExcel(mensaje); estado('cargaEstado', mensaje); }
  }

  function jsonParaDescargar() {
    var copia = JSON.parse(JSON.stringify(DATOS));
    (copia.planillas || []).forEach(function (p) {
      delete p._i;
      (p.filas || []).forEach(function (f) {
        delete f.fecha; delete f.razon_social; delete f.reparto;
      });
    });
    return JSON.stringify(copia, null, 2);
  }

  function traerDelExcel() {
    var E = window.ExtractorPlanillas;
    if (!E || !E.listo()) {
      estadoExcel('Primero cargá la copia datos/ABM_Pedidos.xlsm.', true);
      return;
    }
    var f = $('inFecha').value || hoy();
    var filtros = {
      razon_social: $('inRazonSocial').value,
      tipo_menu: $('inTipoMenu').value,
      agrupador: $('inAgrupador').value
    };
    estadoExcel('Extrayendo las planillas de ' + f + '…');
    try {
      var datos = E.extraer(f, filtros);
      if (!datos.planillas.length) { throw new Error('No hay planillas para ' + datos.fecha_txt + ' con esos filtros.'); }
      var r = datos.resumen;
      $('pedidoTexto').value = 'Extracción local — sin chat, sin macro\n' +
        'Fecha: ' + datos.fecha_txt + '\nExcel: ' + datos.excel + '\n' +
        'Filtros: razón social=' + filtros.razon_social + '; tipo de menú=' + filtros.tipo_menu +
        '; agrupador TM=' + filtros.agrupador + '\n' +
        'Planillas: ' + r.planillas + '\nEstablecimientos: ' + r.establecimientos + '\nFilas: ' + r.filas + '\n\n' +
        'En Odoo el campo "extra" equivale a las observaciones del Excel.';
      $('btnDescargarJson').disabled = false;
      aplicarDatos(datos, 'Planillas del ' + datos.fecha_txt + ' traídas del Excel: ' +
        r.planillas + ' planillas y ' + r.filas + ' filas.');
      prepararCargaOdoo();
    } catch (e) {
      estadoExcel('Error: ' + (e && e.message ? e.message : e), true);
    }
  }
  function initEventos() {
    try {
    try { window.__initEventosRan = true; } catch(e){}
    $('btnTema').addEventListener('click', function () {
      var actual = document.documentElement.getAttribute('data-tema');
      var nuevo = actual === 'oscuro' ? 'claro' : 'oscuro';
      document.documentElement.setAttribute('data-tema', nuevo);
      try { localStorage.setItem('planillas.tema', nuevo); } catch (e) { }
      this.textContent = nuevo === 'oscuro' ? 'Tema claro' : 'Tema oscuro';
    });
    $('btnTema').textContent = document.documentElement.getAttribute('data-tema') === 'oscuro' ? 'Tema claro' : 'Tema oscuro';

    $('buscar').addEventListener('input', function () { busqueda = norm(this.value); refrescar(); });
    // Encabezado que se esconde solo (vista completa): el asa lo fija o lo suelta.
    (function () {
      var zona = $('zonaCab'), cab = document.querySelector('header');
      if (!zona || !cab) { return; }
      zona.addEventListener('click', function () { document.body.classList.toggle('cab-abierta'); });
      // Un botón queda con el foco después del clic y dejaría el encabezado abierto: se suelta al salir.
      cab.addEventListener('mouseleave', function () {
        var a = document.activeElement;
        if (a && cab.contains(a) && (a.tagName === 'BUTTON' || a.tagName === 'A')) { a.blur(); }
      });
      cab.addEventListener('change', function (ev) {
        if (document.body.classList.contains('inmersivo') && ev.target && ev.target.tagName === 'SELECT') { ev.target.blur(); }
      });
      document.addEventListener('keydown', function (ev) {
        if (ev.key === 'Escape') { document.body.classList.remove('cab-abierta'); }
      });
    })();
    $('filtroEstablecimiento').addEventListener('input', function () {
      filtroEst = norm(this.value); renderDetalle();
    });
    $('btnLimpiarEst').addEventListener('click', function () {
      filtroEst = ''; $('filtroEstablecimiento').value = ''; this.hidden = true; renderDetalle();
    });
    $('filtro').addEventListener('change', function () { filtro = this.value; refrescar(); });
    $('orden').addEventListener('change', function () { orden = this.value; refrescar(); });


    $('btnPedir').addEventListener('click', function () { mostrar('pedir'); autoCargarExcel(); });
    $('btnCerrarPedir').addEventListener('click', function () { mostrar(null); });
    $('inExcel').addEventListener('change', function () { leerArchivoExcel(this.files[0]); });
    ['selFechas', 'selFechaRapida'].forEach(function (id) {
      var sel = $(id);
      if (sel) { sel.addEventListener('change', function () { alCambiarFecha(this.value); }); }
    });
    $('btnTraer').addEventListener('click', traerDelExcel);
    $('btnDescargarJson').addEventListener('click', function () {
      descargar('planillas_' + (DATOS && DATOS.fecha ? DATOS.fecha : hoy()) + '.json',
        jsonParaDescargar(), 'application/json;charset=utf-8');
    });

    var btnAbm = $('btnRefrescarAbm'), inAbm = $('inAbmRefresh');
    if (btnAbm && inAbm) {
      btnAbm.addEventListener('click', function () { inAbm.click(); });
      inAbm.addEventListener('change', function () {
        leerAbmParaDiario(this.files[0]);
        this.value = '';
      });
    }


    // "DIARIO completo" sólo sirve si el archivo existe junto a la app: en la web se oculta si no está.
    var enlaceDiario = $('btnDiarioCompleto');
    if (enlaceDiario && /^https?:$/.test(location.protocol)) {
      fetch(enlaceDiario.getAttribute('href'), { method: 'HEAD' })
        .then(function (r) { if (!r.ok) { enlaceDiario.hidden = true; } })
        .catch(function () { enlaceDiario.hidden = true; });
    }

    var btnTraerDia = $('btnTraerDia');
    if (btnTraerDia) {
      btnTraerDia.addEventListener('click', abrirTraerDia);
      $('btnCerrarTraer').addEventListener('click', function () { mostrar(null); });
      $('btnTraerRango').addEventListener('click', traerPlanillasDia);
      $('inTraerDesde').addEventListener('change', function () {
        var h = $('inTraerHasta');
        if (!h.value || h.value < this.value) { h.value = this.value; }
      });
    }

    $('btnCargar').addEventListener('click', function () { prepararCargaOdoo(); });
    $('btnCerrarCarga').addEventListener('click', function () { mostrar(null); });


    function renderOdoo() {
      var nom = $('nomOdoo'), dz = $('dzOdoo'), btn = $('btnComparar'), lista = $('listaOdoo');
      if (!archivosOdoo.length) {
        nom.textContent = 'Arrastrá uno o varios archivos o hacé clic para elegirlos';
        dz.classList.remove('con-archivo');
        btn.disabled = true;
        if (lista) { lista.textContent = ''; }
        estado('cargaEstado', 'Planillas listas. Cargá uno o varios archivos de Odoo.');
        return;
      }
      nom.textContent = archivosOdoo.length + ' archivo(s) de Odoo cargado(s)';
      dz.classList.add('con-archivo');
      btn.disabled = false;
      if (lista) { lista.textContent = archivosOdoo.map(function (f, i) { return (i + 1) + '. ' + f.name; }).join('\n'); }
      estado('cargaEstado', 'Odoo: ' + archivosOdoo.length + ' archivo(s) listo(s) para comparar.');
    }
    function agregarOdoo(files) {
      var arr = Array.prototype.slice.call(files || []);
      arr.forEach(function (f) {
        if (!archivosOdoo.some(function (x) { return x.name === f.name && x.size === f.size && x.lastModified === f.lastModified; })) {
          archivosOdoo.push(f);
        }
      });
      renderOdoo();
    }
    function dropzone(idInput, idZone, cb) {
      var input = $(idInput), zone = $(idZone);
      input.addEventListener('change', function () { if (input.files && input.files.length) { cb(input.files); input.value = ''; } });
      ['dragenter', 'dragover'].forEach(function (ev) {
        zone.addEventListener(ev, function (e) { e.preventDefault(); zone.classList.add('activo'); });
      });
      ['dragleave', 'drop'].forEach(function (ev) {
        zone.addEventListener(ev, function (e) { e.preventDefault(); zone.classList.remove('activo'); });
      });
      zone.addEventListener('drop', function (e) { if (e.dataTransfer.files && e.dataTransfer.files.length) { cb(e.dataTransfer.files); } });
    }
    dropzone('inJson', 'dzJson', function (files) {
      var f = files[0]; if (!f) { return; }
      archivoJson = f; $('nomJson').textContent = f.name; $('dzJson').classList.add('con-archivo');
      $('btnComparar').disabled = !archivosOdoo.length;
      estado('cargaEstado', 'Planillas: ' + f.name + '. ' + (archivosOdoo.length ? 'Listo para comparar.' : 'Falta el archivo de Odoo.'));
    });
    dropzone('inOdoo', 'dzOdoo', function (files) { agregarOdoo(files); });
    $('btnQuitarOdoo').addEventListener('click', function () { archivosOdoo = []; renderOdoo(); });
    $('btnComparar').addEventListener('click', async function () {
      if (!archivosOdoo.length) { return; }
      this.disabled = true;
      try {
        var datos;
        if (archivoJson) {
          estado('cargaEstado', 'Leyendo planillas…');
          datos = JSON.parse(await archivoJson.text());
        } else {
          datos = JSON.parse(JSON.stringify(DATOS));
          delete datos.comparacion;
        }
        var todas = [];
        todas._hojasOmitidas = [];
        var nombres = [];
        var wave = '';
        for (var ai = 0; ai < archivosOdoo.length; ai++) {
          var archivo = archivosOdoo[ai];
          var nombre = archivo.name;
          nombres.push(nombre);
          estado('cargaEstado', 'Leyendo Odoo (' + (ai + 1) + '/' + archivosOdoo.length + '): ' + nombre);
          var buf = await archivo.arrayBuffer();
          var filas;
          if (/\.pdf$/i.test(nombre)) {
            try {
              filas = aplanarGrillaPdf(await filasPdfPlanillas(buf, nombre, datos.fecha || ''));
            } catch (e) {
              if (e && e.message === 'NO_ES_LISTA_DE_PRODUCTOS') {
                filas = await filasPdf(buf, nombre, datos.fecha || '');
              } else { throw e; }
            }
          } else if (/\.csv$/i.test(nombre)) {
            filas = filasCsv(new TextDecoder('utf-8').decode(buf));
            filas = filasTabulares(filas, nombre, datos.fecha || '');
          } else {
            var filasBrutas = await filasExcel(buf);
            var porHoja = {};
            filasBrutas.forEach(function (f) {
              var h = f._hoja || nombre;
              (porHoja[h] = porHoja[h] || []).push(f);
            });
            var hojas = Object.keys(porHoja);
            filas = [];
            var hojasOmitidas = [];
            hojas.forEach(function (h) {
              try {
                filas = filas.concat(filasTabulares(porHoja[h], h, datos.fecha || ''));
              } catch (e) {
                console.warn('Odoo: hoja omitida', h, e && e.message ? e.message : e);
                hojasOmitidas.push(h + ': ' + (e && e.message ? e.message : e));
              }
            });
            if (!filas.length) { throw new Error('No se pudo leer ninguna fila del archivo de Odoo (' + nombre + ').' + (hojasOmitidas.length ? ' Hojas omitidas: ' + hojasOmitidas.join(' | ') : '')); }
            if (hojasOmitidas.length) { console.warn('Odoo hojas omitidas', hojasOmitidas); }
            if (hojasOmitidas.length) { (todas._hojasOmitidas = todas._hojasOmitidas || []).push.apply(todas._hojasOmitidas, hojasOmitidas.map(function(x){ return nombre + '::' + x; })); }
          }
          if (!filas.length) { throw new Error('No se pudo leer ninguna fila del archivo de Odoo (' + nombre + ').'); }
          for (var fi = 0; fi < filas.length; fi++) {
            if (!wave && filas[fi].fecha) { wave = filas[fi].fecha; }
            todas.push(filas[fi]);
          }
        }
        estado('cargaEstado', 'Comparando…');
        var comp = comparar(datos, todas, nombres.join(', '));
        comp.wave = wave;
        comp.archivosOdoo = nombres.slice();
        comp.hojasOmitidas = todas._hojasOmitidas || [];
        datos.comparacion = comp;
        var msg = 'Comparación lista. Odoo: ' + todas.length + ' filas de ' + nombres.length + ' archivo(s)' +
          (wave ? ' · WAVE ' + wave : '') +
          (datos.fecha && wave && datos.fecha !== wave ? ' (Excel: ' + datos.fecha + ')' : '');
        if (comp.hojasOmitidas.length) { msg += '. Hojas omitidas: ' + comp.hojasOmitidas.join(' | '); }
        aplicarDatos(datos, msg + '.');
        mostrar(null);
      } catch (e) {
        estado('cargaEstado', 'Error: ' + (e && e.message ? e.message : e), true);
      } finally { this.disabled = false; }
    });

    $('btnImprimir').addEventListener('click', function () { window.print(); });
    $('btnDescargar').addEventListener('click', function () {
      var guardadas = $('aprendidasGuardadas');
      if (guardadas) { guardadas.textContent = JSON.stringify(aprendidas); }
      var ta = $('pedidoTexto');
      if (ta) { ta.textContent = ta.value || ''; }
      var datosEl = $('datos');
      if (datosEl && DATOS) { datosEl.textContent = JSON.stringify(DATOS); }
      var html = '<!DOCTYPE html>\n' + document.documentElement.outerHTML;
      descargar('Planillas_Excel_vs_Odoo.html', html, 'text/html;charset=utf-8');
    });

    // Aprendidas
    $('btnAprendidas').addEventListener('click', function () { renderAprendidas(); mostrar('aprendidas'); });
    $('btnCerrarAprendidas').addEventListener('click', function () { mostrar(null); });
    $('btnBorrarAprendidas').addEventListener('click', function () {
      aprendidas = {}; reaplicarAprendidas(); guardarAprendidas(); renderAprendidas(); refrescar();
    });
    $('btnExportarAprendidas').addEventListener('click', function () {
      descargar('aprendidas_planillas.json', JSON.stringify(aprendidas, null, 2), 'application/json');
    });
    $('btnImportarAprendidas').addEventListener('click', function () { $('inAprendidas').click(); });
    $('inAprendidas').addEventListener('change', async function () {
      if (!this.files[0]) { return; }
      try { aprendidas = JSON.parse(await this.files[0].text()); reaplicarAprendidas(); guardarAprendidas(); renderAprendidas(); refrescar(); }
      catch (e) { alert('No se pudo leer el archivo de aprendidas.'); }
    });

    // Actualizaciones
    $('btnActualizar').addEventListener('click', function () {
      mostrar('actualizar');
      var meta = document.querySelector('meta[name="app-version"]');
      $('verInstalada').textContent = meta ? meta.content : '—';
    });
    $('btnCerrarActualizar').addEventListener('click', function () { mostrar(null); });
    $('btnGuardarUrl').addEventListener('click', function () {
      try { localStorage.setItem('planillas.actualizaciones.url', $('inUrlNube').value.trim()); estado('actEstado', 'Dirección guardada.'); }
      catch (e) { estado('actEstado', 'No se pudo guardar.', true); }
    });
    $('btnBuscarAct').addEventListener('click', async function () {
      var url = $('inUrlNube').value.trim();
      if (!url) { estado('actEstado', 'Ingresá la dirección de la nube.', true); return; }
      try {
        var r = await fetch(url.replace(/\/$/, '') + '/version.json?t=' + Date.now(), { cache: 'no-store' });
        var j = await r.json();
        if (!j || !j.version) { throw new Error('version.json sin versión'); }
        if (j.version !== $('verInstalada').textContent) {
          $('avisoTexto').textContent = 'Hay una versión nueva: ' + j.version;
          $('avisoActualizacion').hidden = false;
          $('btnActualizarSitio').dataset.url = url.replace(/\/$/, '') + '/index.html';
          $('btnActualizar').classList.add('hay-actualizacion');
        } else { estado('actEstado', 'Ya tenés la última versión.'); }
      } catch (e) { estado('actEstado', 'No se pudo buscar actualizaciones.', true); }
    });
    $('btnActualizarSitio').addEventListener('click', function () {
      if (this.dataset.url) { window.open(this.dataset.url, '_blank'); }
    });
    dropzone('inActualizar', 'dzActualizar', function (f) {
      $('nomActualizar').textContent = f.name; $('btnAplicarActualizacion').disabled = false;
      window.__archivoActualizar = f;
    });
    $('btnAplicarActualizacion').addEventListener('click', async function () {
      if (!window.__archivoActualizar) { return; }
      var html = await window.__archivoActualizar.text();
      document.open(); document.write(html); document.close();
    });
    try {
      var urlGuardada = localStorage.getItem('planillas.actualizaciones.url');
      if (urlGuardada) { $('inUrlNube').value = urlGuardada; }
      var metaUpdate = document.querySelector('meta[name="app-update-url"]');
      if (!urlGuardada && metaUpdate && metaUpdate.content) { $('inUrlNube').value = metaUpdate.content; }
    } catch (e) { }
    } catch (e) { console.error('initEventos', e); }
  }
  function guardarAprendidas() {
    var json = JSON.stringify(aprendidas);
    var el = $('aprendidasGuardadas');
    if (el) { el.textContent = json.replace(/<\//g, '<\\/'); }
    try { localStorage.setItem(APR_KEY, json); } catch (e) { }
    try { localStorage.setItem('planillas.aprendidas.backup.v1', json); } catch (e) { }
    var n = Object.keys(aprendidas).length;
    $('nAprendidas').textContent = n;
    $('btnAprendidas').classList.toggle('con-reglas', n > 0);
  }
  function renderAprendidas() {
    var claves = Object.keys(aprendidas);
    $('listaAprendidas').innerHTML = claves.length
      ? '<div class="apr-lista">' + claves.map(function (k) {
          var A = aprendidas[k] || {};
          var desc = (A.a || A.b) ? (esc(A.a || '—') + ' → ' + esc(A.b || '—')) : esc(k.replace(/^(apr:|marca:|eq:)/, ''));
          return '<div class="apr-item">' +
            '<span class="apr-tipo">' + esc(A.tipo || 'No importante') + '</span>' +
            '<span class="apr-txt">' + desc + '</span>' +
            '<span class="apr-donde">' + esc(A.donde || '') + '</span>' +
            '<button class="apr-borrar-una" data-apr="' + esc(k) + '" title="Borrar esta aprendida">Borrar</button>' +
            '</div>';
        }).join('') + '</div>'
      : '<div class="vacio-lista">Todavía no marcaste ninguna diferencia como no importante.</div>';
    Array.prototype.forEach.call($('listaAprendidas').querySelectorAll('.apr-borrar-una'), function (btn) {
      btn.addEventListener('click', function () {
        delete aprendidas[btn.getAttribute('data-apr')]; reaplicarAprendidas();
        guardarAprendidas(); renderAprendidas(); refrescar();
      });
    });
    guardarAprendidas();
  }

  var iniciado = false;
  function iniciar() {
    if (iniciado) { return; }
    iniciado = true;
    preparar();
    initEventos();
    guardarAprendidas();
  }

  global.MotorPlanillas = {
    iniciar: iniciar,
    _interno: {
      comparar: comparar, filasTabulares: filasTabulares, filasPdf: filasPdf,
      filasPdfPlanillas: filasPdfPlanillas, aplanarGrillaPdf: aplanarGrillaPdf,
      lineasDeRuns: lineasDeRuns, filasExcel: filasExcel, norm: norm, uni: uni, num: num,
      estKey: estKey, puntosProducto: puntosProducto, menuFamilia: menuFamilia,
      compararMatriz: compararMatriz, finalizarComparacion: finalizarComparacion,
      menuEquivalente: menuEquivalente, puntosProducto: puntosProducto,
      familiaProducto: familiaProducto, productosEquivalentes: productosEquivalentes,
      esViandaGenerica: esViandaGenerica, scoreCandidato: null
    }
  };
})(window);
