/* Extracción de planillas directamente en el navegador.
 * Usa SheetJS (XLSX) para leer una copia de ABM_Pedidos.xlsm sin ejecutar
 * ninguna macro. Reproduce exactamente la lógica de extraer_planillas.py,
 * que lee la hoja BASE DE INFORMES / BasePedidos.
 *
 * Expone window.ExtractorPlanillas:
 *   cargar(arrayBuffer, nombre) -> cantidad de filas útiles
 *   fechas()                    -> array de fechas DD/MM/YYYY ordenadas
 *   extraer(fecha, filtros)     -> el mismo JSON que extraer_planillas.py
 */
(function (global) {
  'use strict';

  var COLUMNAS = {
    fecha: 'Fecha Entrega',
    pedido: 'Número Pedido',
    obs_pedido: 'Observación Pedido',
    obs_remito: 'Observación Remito',
    cod_producto: 'Código Producto',
    prod_corto: 'Nombre Corto Producto',
    producto: 'Nombre Largo Producto',
    desc_producto: 'Descripción Producto',
    tipo_producto: 'Tipo Producto',
    menu_corto: 'Nombre Corto Menú',
    menu_largo: 'Nombre Largo Menú',
    tipo_menu: 'Tipo Menú',
    agrupador: 'Agrupador TM',
    modalidad: 'Modalidad',
    unidad_negocio: 'Unidad de Negocio',
    cod_est: 'Código Establecimiento',
    establecimiento: 'Descripción Establecimiento',
    telefono: 'Teléfono Establecimiento',
    localidad: 'Localidad',
    direccion: 'Dirección Establecimiento',
    cliente: 'Cliente',
    razon_social: 'Razón Social',
    reparto: 'Reparto',
    cupo: 'Cupo Pedido',
    um_pedido: 'Unidad Medida Pedido',
    cant_base: 'Cantidad Base Pedido',
    cant_final: 'Cantidad Final Pedido',
    cant_entregar: 'Cantidad a Entregar',
    cant_menu: 'Cantidad Menú',
    cant_producto: 'Cantidad Producto',
    um_entrega: 'Unidad Medida Entrega'
  };

  // Detalle diario del azúcar que no pasa por BASE DE INFORMES (R1, etc.).
  var COLUMNAS_PEDIDOS = {
    fecha: 'Fecha Entrega',
    pedido: 'Número Pedido',
    obs_pedido: 'Observación Pedido',
    obs_remito: 'Observación Remito',
    cliente: 'Cliente',
    establecimiento: 'Establecimiento',
    reparto: 'Reparto',
    menu_corto: 'Nombre Corto Menú',
    menu_largo: 'Nombre Largo Menú',
    producto: 'Producto',
    um: 'Unidad de Medida',
    cant_entregar: 'Cantidad a Entregar',
    cupo: 'Cupo Pedido'
  };

  var CLAVES = Object.keys(COLUMNAS);
  var CLAVES_PEDIDOS = Object.keys(COLUMNAS_PEDIDOS);
  var estado = { nombre: '', filas: [], pedidos: [], idx: {}, fechas: [] };

  function norm(txt) {
    if (txt === null || txt === undefined) { return ''; }
    return String(txt).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/\s+/g, ' ').trim();
  }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function texto(v) { return v === null || v === undefined ? '' : String(v).trim(); }
  function numero(v) {
    if (v === null || v === undefined || v === '') { return null; }
    if (typeof v === 'number') { return isFinite(v) ? v : null; }
    var s = String(v).trim().replace(/ /g, '');
    if (!s) { return null; }
    // Notación científica del caché: 8.2000000000000007E-3 = 0,0082 kg.
    // Quitar el punto convertiría 8,2e-3 en 8,2e13.
    if (/^[+-]?\d+(\.\d+)?[eE][+-]?\d+$/.test(s)) {
      var c = parseFloat(s);
      return isNaN(c) ? null : c;
    }
    if (s.indexOf(',') !== -1) { s = s.replace(/\./g, '').replace(',', '.'); }
    else if ((s.match(/\./g) || []).length > 1) { s = s.replace(/\./g, ''); }
    var n = parseFloat(s);
    return isNaN(n) ? null : n;
  }
  function fechaTxt(v) {
    if (v instanceof Date) { return pad(v.getDate()) + '/' + pad(v.getMonth() + 1) + '/' + v.getFullYear(); }
    if (typeof v === 'number' && v > 20000 && v < 60000) {
      return fechaTxt(new Date(Math.round((v - 25569) * 86400000)));
    }
    var s = texto(v);
    var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) { return m[3] + '/' + m[2] + '/' + m[1]; }
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) { return pad(+m[1]) + '/' + pad(+m[2]) + '/' + m[3]; }
    return s.slice(0, 10);
  }
  function fechaIso(s) {
    var m = texto(s).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    return m ? m[3] + '-' + pad(+m[2]) + '-' + pad(+m[1]) : texto(s);
  }
  function isoDate(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function esMartesIso(iso) { var d = new Date(iso + 'T00:00:00'); return d.getDay() === 2; }
  function semanaLunVieIso(iso) {
    var d = new Date(iso + 'T00:00:00'); var day = d.getDay(); var diff = (day + 6) % 7;
    var lun = new Date(d.getFullYear(), d.getMonth(), d.getDate() - diff);
    var out = []; for (var i = 0; i < 5; i++) { var x = new Date(lun.getFullYear(), lun.getMonth(), lun.getDate() + i); out.push(isoDate(x)); } return out;
  }
  function esAzucarSemanal(producto) {
    var n = norm(producto);
    return n.indexOf('AZUCAR') >= 0 && !/SIN\s+AZUCAR/.test(n) && (/1\s*KG/.test(n) || /X\s*1\s*KG/.test(n) || /X1KG/.test(n));
  }
  function menuDesdeCorto(menuCorto) {
    var n = norm(menuCorto);
    if (!n) { return ''; }
    var tokens = n.split(' ');
    var pref = tokens[0];
    if (pref === 'COM' || pref === 'COMEDOR') { pref = 'COMEDOR'; }
    else if (pref === 'VIA') { pref = 'VIANDA'; }
    else if (pref === 'LCG') { pref = 'LISTO CONSUMO'; }
    var descartar = /^(LUNES|MARTES|MIERCOLES|JUEVES|VIERNES|SABADO|DOMINGO|VERANO|INV|MENU|MODIFICADO|\d+)$/;
    var sufix = tokens.slice(1).filter(function (t) { return t && !descartar.test(t); });
    return sufix.length ? pref + ' ' + sufix[sufix.length - 1] : pref;
  }
  function agrupadorDesdeCorto(menuCorto) {
    var n = norm(menuCorto);
    if (!n) { return ''; }
    var pref = n.split(' ')[0];
    if (pref === 'COM') { return 'COMEDOR'; }
    if (pref === 'VIA') { return 'VIANDA'; }
    return pref;
  }
  function cantTxt(n) {
    if (n === null || n === undefined) { return ''; }
    return String(parseFloat(Number(n).toPrecision(6)));
  }
  function get(r, clave) {
    var i = estado.idx[clave];
    return i === undefined || i === null || i >= r.length ? null : r[i];
  }

  // Lee el libro y guarda sólo las columnas que usa el comparador.
  function cargar(buffer, nombre) {
    if (typeof XLSX === 'undefined') { throw new Error('Falta el lector de Excel (SheetJS).'); }
    var wb = XLSX.read(buffer, { type: 'array', cellDates: true, bookVBA: false });
    var hoja = (wb.SheetNames || []).filter(function (n) { return norm(n) === norm('BASE DE INFORMES'); })[0];
    if (!hoja) { throw new Error('No se encontró la hoja BASE DE INFORMES en ' + (nombre || 'el Excel')); }
    var matriz = XLSX.utils.sheet_to_json(wb.Sheets[hoja], {
      header: 1, raw: true, cellDates: true, defval: null, blankrows: true
    });
    var encabezados = (matriz[2] || []).map(norm); // fila 3, como en Python
    estado.idx = {};
    CLAVES.forEach(function (k) {
      var i = encabezados.indexOf(norm(COLUMNAS[k]));
      estado.idx[k] = i < 0 ? null : i;
    });
    if (estado.idx.fecha === null) { throw new Error('No se encontró la columna Fecha Entrega.'); }

    estado.nombre = nombre || 'ABM_Pedidos.xlsm';
    estado.filas = [];
    estado.pedidos = [];
    var vistas = {};
    for (var r = 3; r < matriz.length; r++) {
      var fila = matriz[r] || [];
      var f = fechaTxt(get(fila, 'fecha'));
      if (!/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(f)) { continue; }
      var rs = texto(get(fila, 'razon_social'));
      var tm = texto(get(fila, 'tipo_menu'));
      var ag = texto(get(fila, 'agrupador'));
      var producto = texto(get(fila, 'producto')) || texto(get(fila, 'prod_corto'));
      if (!producto) { continue; }
      var cant = numero(get(fila, 'cant_entregar'));
      var obsPedido = texto(get(fila, 'obs_pedido'));
      var obsRemito = texto(get(fila, 'obs_remito'));
      estado.filas.push({
        fecha: f,
        razon_social: rs,
        pedido: texto(get(fila, 'pedido')),
        menu: tm,
        menu_corto: texto(get(fila, 'menu_corto')),
        agrupador: ag,
        modalidad: texto(get(fila, 'modalidad')),
        establecimiento: texto(get(fila, 'establecimiento')),
        codigo_establecimiento: texto(get(fila, 'cod_est')),
        localidad: texto(get(fila, 'localidad')),
        direccion: texto(get(fila, 'direccion')),
        observacion_pedido: obsPedido,
        observacion_remito: obsRemito,
        extra: obsPedido || obsRemito,
        cupo: numero(get(fila, 'cupo')),
        producto: producto,
        tipo_producto: texto(get(fila, 'tipo_producto')),
        unidad: texto(get(fila, 'um_entrega')),
        cantidad: cant,
        cantidad_txt: cantTxt(cant),
        reparto: texto(get(fila, 'reparto')) || '(SIN REPARTO)'
      });
      vistas[f] = 1;
    }
    // Azúcar semanal de repartos que no está en BASE DE INFORMES.
    var hojaPedidos = (wb.SheetNames || []).filter(function (n) { return norm(n) === norm('PEDIDOS SIN ENTREGAR'); })[0];
    if (hojaPedidos) {
      var mp = XLSX.utils.sheet_to_json(wb.Sheets[hojaPedidos], {
        header: 1, raw: true, cellDates: true, defval: null, blankrows: true
      });
      var encP = (mp[2] || []).map(norm);
      var idxP = {};
      CLAVES_PEDIDOS.forEach(function (k) {
        var i = encP.indexOf(norm(COLUMNAS_PEDIDOS[k]));
        idxP[k] = i < 0 ? null : i;
      });
      function getP(r, clave) {
        var i = idxP[clave];
        return i === null || i === undefined || i >= r.length ? null : r[i];
      }
      for (var rp = 3; rp < mp.length; rp++) {
        var filaP = mp[rp] || [];
        var prodP = texto(getP(filaP, 'producto'));
        if (!esAzucarSemanal(prodP)) { continue; }
        var fP = fechaTxt(getP(filaP, 'fecha'));
        if (!/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(fP)) { continue; }
        var cantP = numero(getP(filaP, 'cant_entregar'));
        var obsPedidoP = texto(getP(filaP, 'obs_pedido'));
        var obsRemitoP = texto(getP(filaP, 'obs_remito'));
        var cortoP = texto(getP(filaP, 'menu_corto'));
        estado.pedidos.push({
          fecha: fP,
          pedido: texto(getP(filaP, 'pedido')),
          razon_social: texto(getP(filaP, 'cliente')),
          reparto: texto(getP(filaP, 'reparto')) || '(SIN REPARTO)',
          establecimiento: texto(getP(filaP, 'establecimiento')),
          codigo_establecimiento: '',
          menu: menuDesdeCorto(cortoP),
          menu_corto: cortoP,
          menu_largo: texto(getP(filaP, 'menu_largo')),
          agrupador: '',
          observacion_pedido: obsPedidoP,
          observacion_remito: obsRemitoP,
          extra: obsPedidoP || obsRemitoP,
          cupo: numero(getP(filaP, 'cupo')),
          producto: prodP,
          tipo_producto: '',
          unidad: 'KG',
          cantidad: cantP,
          cantidad_txt: cantTxt(cantP),
          desdePedidos: true
        });
      }
    }

    estado.fechas = Object.keys(vistas).sort(function (a, b) { return fechaIso(a).localeCompare(fechaIso(b)); });
    return estado.filas.length;
  }

  function fechas() { return estado.fechas.slice(); }
  function listo() { return estado.filas.length > 0; }
  function nombre() { return estado.nombre; }

  function extraer(fecha, filtros) {
    if (!listo()) { throw new Error('Primero cargá el Excel (ABM_Pedidos.xlsm).'); }
    filtros = filtros || {};
    var fFecha = fechaTxt(fecha);
    var isoFecha = fechaIso(fFecha);
    var martes = esMartesIso(isoFecha);
    var semanaSet = {}; if (martes) { semanaLunVieIso(isoFecha).forEach(function (d) { semanaSet[d] = 1; }); }
    var rsF = norm(filtros.razon_social || '(Todas)');
    var tmF = norm(filtros.tipo_menu || '(Todas)');
    var agF = norm(filtros.agrupador || '(Todas)');

    var porReparto = {}, menus = {}, razones = {}, azucarSemana = {};
    var menuMetaFecha = {};
    estado.filas.forEach(function (f) {
      var fIso = fechaIso(f.fecha);
      if (martes && fIso === isoFecha) {
        var mk = [norm(f.reparto), norm(f.establecimiento), isoFecha].join('||');
        if (!menuMetaFecha[mk]) {
          menuMetaFecha[mk] = {
            menu: f.menu, menu_corto: f.menu_corto, agrupador: f.agrupador,
            modalidad: f.modalidad, establecimiento: f.establecimiento,
            codigo_establecimiento: f.codigo_establecimiento, localidad: f.localidad,
            direccion: f.direccion, observacion_pedido: f.observacion_pedido,
            observacion_remito: f.observacion_remito, cupo: f.cupo,
            tipo_producto: f.tipo_producto, unidad: f.unidad
          };
        }
      }
      var esAz = esAzucarSemanal(f.producto);
      if (martes && esAz && semanaSet[fIso]) {
        if (rsF !== '(TODAS)' && norm(f.razon_social) !== rsF) { return; }
        if (tmF !== '(TODAS)' && norm(f.menu) !== tmF) { return; }
        if (agF !== '(TODAS)' && norm(f.agrupador) !== agF) { return; }
        var key = [norm(f.reparto), norm(f.codigo_establecimiento) || norm(f.establecimiento), norm(f.menu_corto), norm(f.menu), norm(f.unidad)].join('||');
        if (!azucarSemana[key]) {
          azucarSemana[key] = {
            pedido: f.pedido, menu: f.menu, menu_corto: f.menu_corto, agrupador: f.agrupador, modalidad: f.modalidad,
            establecimiento: f.establecimiento, codigo_establecimiento: f.codigo_establecimiento, localidad: f.localidad,
            direccion: f.direccion, observacion_pedido: f.observacion_pedido, observacion_remito: f.observacion_remito,
            extra: f.extra, cupo: f.cupo, producto: f.producto, tipo_producto: f.tipo_producto, unidad: f.unidad,
            cantidad: 0, cantidad_txt: '0', reparto: f.reparto, razon_social: f.razon_social, azucar_semanal: true, semana_fechas: {}
          };
        }
        if (f.cantidad !== null) { azucarSemana[key].cantidad += f.cantidad; }
        azucarSemana[key].semana_fechas[fIso] = 1;
        if (fIso === isoFecha) {
          azucarSemana[key].pedido = f.pedido; azucarSemana[key].menu = f.menu; azucarSemana[key].menu_corto = f.menu_corto;
          azucarSemana[key].agrupador = f.agrupador; azucarSemana[key].modalidad = f.modalidad; azucarSemana[key].establecimiento = f.establecimiento;
          azucarSemana[key].codigo_establecimiento = f.codigo_establecimiento; azucarSemana[key].localidad = f.localidad;
          azucarSemana[key].direccion = f.direccion; azucarSemana[key].observacion_pedido = f.observacion_pedido;
          azucarSemana[key].observacion_remito = f.observacion_remito; azucarSemana[key].extra = f.extra; azucarSemana[key].cupo = f.cupo;
          azucarSemana[key].producto = f.producto; azucarSemana[key].tipo_producto = f.tipo_producto; azucarSemana[key].unidad = f.unidad;
          azucarSemana[key].reparto = f.reparto; azucarSemana[key].razon_social = f.razon_social;
        }
        return;
      }
      if (f.fecha !== fFecha) { return; }
      if (martes && esAz) { return; } // reemplazado por agregado semanal
      if (rsF !== '(TODAS)' && norm(f.razon_social) !== rsF) { return; }
      if (tmF !== '(TODAS)' && norm(f.menu) !== tmF) { return; }
      if (agF !== '(TODAS)' && norm(f.agrupador) !== agF) { return; }
      if (!porReparto[f.reparto]) { porReparto[f.reparto] = []; }
      porReparto[f.reparto].push(f);
      if (f.menu) { menus[f.menu] = 1; }
      if (f.razon_social) { razones[f.razon_social] = 1; }
    });

    // Completar el azúcar semanal desde PEDIDOS SIN ENTREGAR sólo donde BASE
    // no cubra esa escuela/fecha (R23 ya viene de BASE y no se duplica).
    if (martes) {
      var cobertura = {};
      function cobKey(rep, id, dia) { return norm(rep) + '||' + norm(id) + '||' + dia + '||KG'; }
      Object.keys(azucarSemana).forEach(function (k) {
        var a = azucarSemana[k];
        Object.keys(a.semana_fechas || {}).forEach(function (dia) {
          if (a.codigo_establecimiento) { cobertura[cobKey(a.reparto, a.codigo_establecimiento, dia)] = 1; }
          cobertura[cobKey(a.reparto, a.establecimiento, dia)] = 1;
        });
      });
      estado.pedidos.forEach(function (p) {
        var fIso = fechaIso(p.fecha);
        if (!semanaSet[fIso]) { return; }
        var reparto = p.reparto || '(SIN REPARTO)';
        var est = p.establecimiento || '';
        var meta = menuMetaFecha[[norm(reparto), norm(est), isoFecha].join('||')];
        var ident = meta ? (norm(meta.codigo_establecimiento) || norm(meta.establecimiento)) : norm(est);
        if (cobertura[cobKey(reparto, ident, fIso)] || cobertura[cobKey(reparto, est, fIso)]) { return; }
        var rs = p.razon_social || '';
        var tm = (meta && meta.menu) || p.menu || '';
        var ag = (meta && meta.agrupador) || '';
        if (rsF !== '(TODAS)' && norm(rs) !== rsF) { return; }
        if (tmF !== '(TODAS)' && norm(tm) !== tmF) { return; }
        if (agF !== '(TODAS)' && norm(ag) !== agF) { return; }
        var key = [norm(reparto), ident || norm(est), 'KG'].join('||');
        if (!azucarSemana[key]) {
          var base = meta ? {
            menu: meta.menu, menu_corto: meta.menu_corto, agrupador: meta.agrupador,
            modalidad: meta.modalidad, establecimiento: meta.establecimiento,
            codigo_establecimiento: meta.codigo_establecimiento, localidad: meta.localidad,
            direccion: meta.direccion, observacion_pedido: meta.observacion_pedido,
            observacion_remito: meta.observacion_remito, cupo: meta.cupo,
            tipo_producto: meta.tipo_producto, unidad: 'KG',
            extra: meta.observacion_pedido || meta.observacion_remito || ''
          } : {
            menu: p.menu, menu_corto: p.menu_corto, agrupador: '', modalidad: '',
            establecimiento: est, codigo_establecimiento: '', localidad: '', direccion: '',
            observacion_pedido: p.observacion_pedido, observacion_remito: p.observacion_remito,
            cupo: p.cupo, tipo_producto: '', unidad: 'KG',
            extra: p.extra || ''
          };
          azucarSemana[key] = Object.assign({}, base, {
            pedido: p.pedido, producto: p.producto, unidad: 'KG',
            cantidad: 0, cantidad_txt: '0', reparto: reparto,
            razon_social: rs, azucar_semanal: true, semana_fechas: {}
          });
        }
        if (p.cantidad !== null) { azucarSemana[key].cantidad += p.cantidad; }
        azucarSemana[key].semana_fechas[fIso] = 1;
        if (fIso === isoFecha) {
          azucarSemana[key].pedido = p.pedido;
          azucarSemana[key].observacion_pedido = p.observacion_pedido;
          azucarSemana[key].observacion_remito = p.observacion_remito;
          azucarSemana[key].extra = p.extra || '';
          azucarSemana[key].menu_corto = p.menu_corto;
          azucarSemana[key].menu = menuDesdeCorto(p.menu_corto);
          azucarSemana[key].cupo = p.cupo;
        }
        if (rs) { razones[rs] = 1; }
      });
    }

    if (martes) {
      Object.keys(azucarSemana).forEach(function (k) {
        var a = azucarSemana[k];
        a.cantidad_txt = cantTxt(a.cantidad);
        a.semana_fechas = Object.keys(a.semana_fechas).sort();
        if (!porReparto[a.reparto]) { porReparto[a.reparto] = []; }
        porReparto[a.reparto].push(a);
        if (a.menu) { menus[a.menu] = 1; }
        if (a.razon_social) { razones[a.razon_social] = 1; }
      });
    }

    var repartos = Object.keys(porReparto).sort(function (a, b) { return norm(a).localeCompare(norm(b)); });
    var planes = [], establecimientos = {}, totalFilas = 0;
    var menuList = Object.keys(menus).sort();
    repartos.forEach(function (reparto) {
      var filasR = porReparto[reparto];
      totalFilas += filasR.length;
      var totales = {};
      filasR.forEach(function (f) {
        establecimientos[norm(f.establecimiento)] = 1;
        if (f.cantidad !== null) {
          if (!totales[f.producto]) { totales[f.producto] = {}; }
          totales[f.producto][f.unidad] = (totales[f.producto][f.unidad] || 0) + f.cantidad;
        }
      });
      planes.push({
        reparto: reparto,
        hoja: /^R/.test(reparto) ? reparto : 'R ' + reparto,
        fecha: fFecha,
        menus: menuList.slice(),
        filas: filasR,
        totales: totales
      });
    });

    var ahora = new Date();
    var stamp = pad(ahora.getDate()) + '/' + pad(ahora.getMonth() + 1) + '/' + ahora.getFullYear() + ' ' +
      pad(ahora.getHours()) + ':' + pad(ahora.getMinutes());
    return {
      titulo: 'Planillas Excel vs Odoo',
      tipo: 'excel',
      fecha: fechaIso(fFecha),
      fecha_txt: fFecha,
      generado: stamp,
      excel: estado.nombre,
      origen: 'Extraído por la app',
      filtros: {
        razon_social: filtros.razon_social || '(Todas)',
        tipo_menu: filtros.tipo_menu || '(Todas)',
        agrupador: filtros.agrupador || '(Todas)'
      },
      razones_sociales: Object.keys(razones).sort(),
      resumen: {
        planillas: planes.length,
        establecimientos: Object.keys(establecimientos).length,
        filas: totalFilas,
        menus: menuList
      },
      planillas: planes
    };
  }

  // Lee el pivote DIARIO (donde se plasman los cambios al apretar "Actualizar"
  // en Excel). No ejecuta macros ni modifica el archivo: sólo lee celdas.
  function cargarDiario(buffer, nombre, meta) {
    if (typeof XLSX === 'undefined') { throw new Error('Falta el lector de Excel (SheetJS).'); }
    var wb = XLSX.read(buffer, { type: 'array', cellDates: true, bookVBA: false });
    var hoja = (wb.SheetNames || []).filter(function (n) { return norm(n) === norm('DIARIO'); })[0];
    if (!hoja) { throw new Error('No se encontró la hoja DIARIO en ' + (nombre || 'el Excel')); }
    var m = XLSX.utils.sheet_to_json(wb.Sheets[hoja], {
      header: 1, raw: true, cellDates: true, defval: null, blankrows: true
    });
    if (m.length < 11) { throw new Error('La hoja DIARIO está vacía.'); }
    var fecha = fechaTxt(m[1] && m[1][1]);
    if (!/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(fecha)) {
      throw new Error('DIARIO no tiene una fecha válida en B2.');
    }
    var repartoF = texto(m[2] && m[2][1]) || '(Todas)';
    var cab = (m[9] || []).map(texto);
    var ums = (m[8] || []).map(texto);
    if (norm(cab[0]) !== 'NOMBRE CORTO MENU') {
      throw new Error('El formato de la hoja DIARIO no es el esperado.');
    }
    var productos = [];
    for (var i = 4; i < cab.length; i++) {
      if (cab[i] && norm(cab[i]) !== 'TOTAL GENERAL') {
        productos.push({ i: i, producto: cab[i], unidad: ums[i] || 'UN' });
      }
    }
    if (!productos.length) { throw new Error('DIARIO no tiene columnas de productos.'); }
    meta = meta || {};
    var iso = fechaIso(fecha);
    var porReparto = {}, total = 0;
    for (var ri = 10; ri < m.length; ri++) {
      var r = m[ri] || [];
      var corto = texto(r[0]);
      if (!corto || norm(corto) === 'TOTAL GENERAL' || norm(corto) === '(EN BLANCO)') { continue; }
      var est = texto(r[2]);
      if (!est) { continue; }
      var cupo = numero(r[3]);
      var obs = texto(r[1]);
      if (norm(obs) === '(EN BLANCO)') { obs = ''; }
      var base = meta[[iso, norm(est), cupo].join('||')] || meta[[iso, norm(est), ''].join('||')] || {};
      var reparto = base.reparto;
      if (!reparto || repartoF !== '(Todas)') { reparto = repartoF; }
      reparto = reparto || '(SIN REPARTO)';
      productos.forEach(function (p) {
        var cant = numero(r[p.i]);
        if (cant === null || cant === 0 || esAzucarSemanal(p.producto)) { return; }
        if (!porReparto[reparto]) { porReparto[reparto] = []; }
        porReparto[reparto].push({
          pedido: base.pedido || '',
          menu: menuDesdeCorto(corto),
          menu_corto: corto,
          agrupador: agrupadorDesdeCorto(corto),
          modalidad: base.modalidad || '',
          establecimiento: est,
          codigo_establecimiento: base.codigo_establecimiento || '',
          localidad: base.localidad || '',
          direccion: base.direccion || '',
          observacion_pedido: obs,
          observacion_remito: '',
          extra: obs,
          cupo: cupo,
          producto: p.producto,
          tipo_producto: base.tipo_producto || '',
          unidad: p.unidad,
          cantidad: cant,
          cantidad_txt: cantTxt(cant),
          _origen: 'DIARIO'
        });
        total++;
      });
    }
    return {
      nombre: nombre || 'ABM_Pedidos.xlsm', fecha: fecha, fechaIso: iso,
      repartoFiltro: repartoF, porReparto: porReparto, filas: total
    };
  }

  global.ExtractorPlanillas = {
    cargar: cargar,
    cargarDiario: cargarDiario,
    fechas: fechas,
    extraer: extraer,
    listo: listo,
    nombre: nombre,
    _norm: norm,
    _fechaTxt: fechaTxt,
    _fechaIso: fechaIso
  };
})(window);
