/**
 * ============================================================================
 *  CAJA DESPENSA — Planilla de Stock, Precios, Costos y Vencimientos por Lote
 * ============================================================================
 *  Cómo instalar:
 *   1. Creá una planilla nueva en Google Sheets (sheets.new).
 *   2. Andá a Extensiones > Apps Script.
 *   3. Borrá el contenido que viene por defecto y pegá TODO este archivo.
 *   4. Verificá que SECRET coincida con SYNC_SECRET de tu app (por defecto: 'despensamym').
 *   5. Guardá (Ctrl+S).
 *   6. Hacé clic en Implementar > Nueva implementación:
 *        - Tipo: Aplicación web
 *        - Ejecutar como: Yo
 *        - Quién tiene acceso: Cualquier persona
 *   7. Copiá la URL que termina en /exec y pegala en la app:
 *        Más > Planilla de Stock y Precios (Sheets).
 *
 *  Pestañas que crea automáticamente:
 *   - Productos   : precio, costo, stock, stock mínimo y vencimiento.
 *   - Lotes       : vencimientos por lote (cantidad y fecha por cada tanda).
 *   - Movimientos : historial automático de descuentos de stock desde la caja.
 */

const SECRET = 'despensamym';

const HOJA_PRODUCTOS = 'Productos';
const HOJA_LOTES = 'Lotes';
const HOJA_MOVIMIENTOS = 'Movimientos';
const MAX_MOVIMIENTOS = 500;

const HEADERS_PRODUCTOS = [
  'Código',            // A (1)
  'Producto',          // B (2)
  'Categoría',         // C (3)
  'Costo',             // D (4)
  'Precio',            // E (5)
  'Stock',             // F (6) -> número o =SUMIF si Usa lotes = Sí
  'Stock mínimo',      // G (7)
  'Vencimiento',       // H (8) -> YYYY-MM-DD (próximo lote si Usa lotes = Sí)
  'Usa lotes',         // I (9) -> Sí / No
  'Por peso (kg)',     // J (10) -> Sí / No
  'Editado en Sheets', // K (11) -> automático
  'ID'                 // L (12) -> interno (no tocar)
];

const HEADERS_LOTES = [
  'Código',            // A (1)
  'Producto',          // B (2)
  'Cantidad',          // C (3)
  'Vencimiento',       // D (4) -> YYYY-MM-DD
  'Editado en Sheets', // E (5) -> automático
  'ID Producto',       // F (6) -> interno (se completa solo al vincular)
  'ID Lote'            // G (7) -> interno (vacío si cargás lote nuevo)
];

const HEADERS_MOVIMIENTOS = [
  'Fecha y hora',      // A (1)
  'Código',            // B (2)
  'Producto',          // C (3)
  'Cambio',            // D (4)
  'Stock resultante',  // E (5)
  'Motivo'             // F (6)
];

/* ================= MENÚ DENTRO DE GOOGLE SHEETS ================= */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏪 Despensa')
    .addItem('Preparar hojas (Productos, Lotes, Movimientos)', 'menuPrepararHojas')
    .addItem('Recalcular fórmulas de Stock y Vencimientos', 'menuRecalcularLotes')
    .addItem('Ver estado de la planilla', 'menuVerEstado')
    .addToUi();
}

function menuPrepararHojas() {
  asegurarHojas_();
  SpreadsheetApp.getUi().alert(
    'Listo. Se prepararon las pestañas "' + HOJA_PRODUCTOS + '", "' + HOJA_LOTES + '" y "' + HOJA_MOVIMIENTOS + '".\n\n' +
    'Ahora podés implementar el script como Aplicación web y subir tu inventario desde la app.'
  );
}

function menuRecalcularLotes() {
  var ss = asegurarHojas_();
  recalcularFormulasYVencimientos_(ss);
  SpreadsheetApp.getUi().alert('Fórmulas de stock y vencimientos más próximos actualizados.');
}

function menuVerEstado() {
  var ss = asegurarHojas_();
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);
  var cantP = Math.max(0, shP.getLastRow() - 1);
  var cantL = Math.max(0, shL.getLastRow() - 1);
  SpreadsheetApp.getUi().alert(
    'Planilla: ' + ss.getName() + '\n' +
    'Productos: ' + cantP + '\n' +
    'Lotes activos: ' + cantL + '\n\n' +
    'Clave (SECRET): ' + SECRET
  );
}

/* ================= TRIGGER AL EDITAR EN GOOGLE SHEETS ================= */

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    var name = sheet.getName();
    var row = e.range.getRow();
    var col = e.range.getColumn();
    if (row < 2) return;

    var tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
    var ahora = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    if (name === HOJA_PRODUCTOS && col >= 1 && col <= 10) {
      sheet.getRange(row, 11).setValue(ahora);
      // Si el usuario cambió "Usa lotes" (col I) a "Sí", ponemos la fórmula SUMIF en Stock (col F)
      if (col === 9) {
        var usaLotes = esSi_(sheet.getRange(row, 9).getValue());
        var prodId = String(sheet.getRange(row, 12).getValue() || '').trim();
        if (usaLotes && prodId) {
          sheet.getRange(row, 6).setFormula(formulaStockLotes_(row));
        }
      }
      return;
    }

    if (name === HOJA_LOTES && col >= 1 && col <= 4) {
      sheet.getRange(row, 5).setValue(ahora);
      var ss = sheet.getParent();
      var shP = ss.getSheetByName(HOJA_PRODUCTOS);
      if (!shP) return;

      // Si el usuario agregó un lote a mano sin ID Producto, intentamos vincularlo por Código o Nombre
      var idProd = String(sheet.getRange(row, 6).getValue() || '').trim();
      var codigo = String(sheet.getRange(row, 1).getValue() || '').trim();
      var prodNombre = String(sheet.getRange(row, 2).getValue() || '').trim();

      if (!idProd && (codigo || prodNombre)) {
        var found = buscarProductoEnHoja_(shP, '', codigo, prodNombre);
        if (found) {
          idProd = found.id;
          sheet.getRange(row, 6).setValue(idProd);
          if (!codigo && found.barcode) sheet.getRange(row, 1).setValue(found.barcode);
          if (!prodNombre && found.name) sheet.getRange(row, 2).setValue(found.name);
        }
      }

      // Si el producto está vinculado, nos aseguramos de que tenga Usa lotes = Sí, fórmula SUMIF y vencimiento próximo
      if (idProd) {
        var prodRow = buscarProductoEnHoja_(shP, idProd, '', '');
        if (prodRow) {
          if (!esSi_(shP.getRange(prodRow.row, 9).getValue())) {
            shP.getRange(prodRow.row, 9).setValue('Sí');
          }
          var fStock = shP.getRange(prodRow.row, 6).getFormula();
          if (!fStock) {
            shP.getRange(prodRow.row, 6).setFormula(formulaStockLotes_(prodRow.row));
          }
          shP.getRange(prodRow.row, 11).setValue(ahora);
          actualizarVencimientoProximoProducto_(ss, prodRow.row, idProd);
        }
      }
    }
  } catch (err) {
    // Silencioso en onEdit simple para no interrumpir la edición
  }
}

/* ================= ENDPOINTS WEB APP (doGet / doPost) ================= */

function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    if (String(params.key || '') !== SECRET) {
      return jsonResponse_({ ok: false, error: 'Clave incorrecta (SECRET no coincide)' });
    }

    var action = String(params.action || 'leerTodo');
    var ss = asegurarHojas_();

    if (action === 'ping') {
      var shP = ss.getSheetByName(HOJA_PRODUCTOS);
      var shL = ss.getSheetByName(HOJA_LOTES);
      var lastP = shP.getLastRow();
      var editados = 0;
      if (lastP >= 2) {
        var colEdit = shP.getRange(2, 11, lastP - 1, 1).getValues();
        for (var i = 0; i < colEdit.length; i++) {
          if (String(colEdit[i][0] || '').trim()) editados++;
        }
      }
      return jsonResponse_({
        ok: true,
        sheetUrl: ss.getUrl(),
        sheetName: ss.getName(),
        productosCount: Math.max(0, lastP - 1),
        lotesCount: Math.max(0, shL.getLastRow() - 1),
        editadosCount: editados
      });
    }

    if (action === 'leerTodo') {
      return jsonResponse_(leerTodo_(ss));
    }

    return jsonResponse_({ ok: false, error: 'Acción GET desconocida: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (lockErr) {
    return jsonResponse_({ ok: false, error: 'La planilla está ocupada, reintentá en unos segundos.' });
  }

  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);

    if (String(body.key || '') !== SECRET) {
      return jsonResponse_({ ok: false, error: 'Clave incorrecta (SECRET no coincide)' });
    }

    var action = String(body.action || '');
    var ss = asegurarHojas_();

    if (action === 'exportarTodo') {
      return jsonResponse_(exportarTodo_(ss, body.products || []));
    }

    if (action === 'aplicarMovimientos') {
      return jsonResponse_(aplicarMovimientos_(ss, body.movimientos || []));
    }

    if (action === 'confirmarImportacion') {
      return jsonResponse_(confirmarImportacion_(ss, body));
    }

    return jsonResponse_({ ok: false, error: 'Acción POST desconocida: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

/* ================= LECTURA COMPLETA (Sheets -> App) ================= */

function leerTodo_(ss) {
  var tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);

  var productos = [];
  var lastP = shP.getLastRow();
  if (lastP >= 2) {
    var rangeP = shP.getRange(2, 1, lastP - 1, HEADERS_PRODUCTOS.length);
    var valsP = rangeP.getValues();
    var formsP = rangeP.getFormulas();

    for (var i = 0; i < valsP.length; i++) {
      var r = valsP[i];
      var nombre = String(r[1] || '').trim();
      var id = String(r[11] || '').trim();
      var codigo = normalizarCodigoTexto_(r[0]);
      if (!nombre && !id && !codigo) continue;

      productos.push({
        fila: i + 2,
        barcode: codigo,
        name: nombre,
        category: String(r[2] || '').trim(),
        cost: aNumero_(r[3]),
        price: aNumero_(r[4]),
        stock: aNumero_(r[5]),
        stockEsFormula: Boolean(formsP[i][5]),
        minStock: r[6] === '' || r[6] === null ? 5 : aNumero_(r[6]),
        expiryDate: normalizarFecha_(r[7], tz),
        hasLots: esSi_(r[8]),
        soldByWeight: esSi_(r[9]),
        editedAt: String(r[10] || '').trim(),
        id: id
      });
    }
  }

  var lotes = [];
  var lastL = shL.getLastRow();
  if (lastL >= 2) {
    var valsL = shL.getRange(2, 1, lastL - 1, HEADERS_LOTES.length).getValues();
    for (var j = 0; j < valsL.length; j++) {
      var rl = valsL[j];
      var codL = normalizarCodigoTexto_(rl[0]);
      var nomL = String(rl[1] || '').trim();
      var qtyL = aNumero_(rl[2]);
      var expL = normalizarFecha_(rl[3], tz);
      var idProdL = String(rl[5] || '').trim();
      var idLotL = String(rl[6] || '').trim();
      if (!codL && !nomL && !idProdL && !qtyL && !expL) continue;

      lotes.push({
        fila: j + 2,
        barcode: codL,
        productName: nomL,
        qty: qtyL,
        expiryDate: expL,
        editedAt: String(rl[4] || '').trim(),
        productId: idProdL,
        lotId: idLotL
      });
    }
  }

  return {
    ok: true,
    sheetUrl: ss.getUrl(),
    sheetName: ss.getName(),
    productos: productos,
    lotes: lotes,
    leidoEn: new Date().toISOString()
  };
}

/* ================= EXPORTACIÓN COMPLETA (App -> Sheets) ================= */

function exportarTodo_(ss, products) {
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);

  var activos = (products || []).filter(function (p) { return p && !p.deleted; });
  activos.sort(function (a, b) {
    var ca = String(a.category || '').toLowerCase();
    var cb = String(b.category || '').toLowerCase();
    if (ca !== cb) return ca < cb ? -1 : 1;
    var na = String(a.name || '').toLowerCase();
    var nb = String(b.name || '').toLowerCase();
    return na < nb ? -1 : (na > nb ? 1 : 0);
  });

  // Limpiar contenido previo debajo del encabezado
  limpiarFilasDatos_(shP, HEADERS_PRODUCTOS.length);
  limpiarFilasDatos_(shL, HEADERS_LOTES.length);

  var filasP = [];
  var filasL = [];
  var filasConLotes = []; // números de fila (1-indexed) en Productos que llevan fórmula SUMIF

  for (var i = 0; i < activos.length; i++) {
    var p = activos[i];
    var rowNum = i + 2;
    var usaLotes = Boolean(p.hasLots);
    var lotesProd = usaLotes ? (p.lots || []).filter(function (l) { return l && Number(l.qty) > 0.0001; }) : [];
    lotesProd.sort(compararLotesFecha_);

    var vtoMostrar = '';
    if (usaLotes) {
      filasConLotes.push(rowNum);
      for (var k = 0; k < lotesProd.length; k++) {
        if (lotesProd[k].expiryDate) { vtoMostrar = lotesProd[k].expiryDate; break; }
      }
      for (var m = 0; m < lotesProd.length; m++) {
        var lt = lotesProd[m];
        filasL.push([
          String(p.barcode || ''),
          String(p.name || ''),
          redondear3_(lt.qty),
          lt.expiryDate || '',
          '',
          String(p.id || ''),
          String(lt.id || '')
        ]);
      }
    } else {
      vtoMostrar = p.expiryDate || '';
    }

    filasP.push([
      String(p.barcode || ''),
      String(p.name || ''),
      String(p.category || ''),
      redondear2_(p.cost || 0),
      redondear2_(p.price || 0),
      usaLotes ? '' : redondear3_(p.stock || 0),
      redondear3_(p.minStock !== undefined && p.minStock !== null ? p.minStock : 5),
      vtoMostrar,
      usaLotes ? 'Sí' : 'No',
      p.soldByWeight ? 'Sí' : 'No',
      '',
      String(p.id || '')
    ]);
  }

  if (filasP.length > 0) {
    // Formato de texto plano para Código e ID antes de escribir (evita notación científica en códigos de barras)
    shP.getRange(2, 1, filasP.length, 1).setNumberFormat('@');
    shP.getRange(2, 12, filasP.length, 1).setNumberFormat('@');
    shP.getRange(2, 1, filasP.length, HEADERS_PRODUCTOS.length).setValues(filasP);

    // Poner fórmulas SUMIF en Stock para los productos con lotes
    for (var f = 0; f < filasConLotes.length; f++) {
      var rn = filasConLotes[f];
      shP.getRange(rn, 6).setFormula(formulaStockLotes_(rn));
    }

    formatearFilasProductos_(shP, 2, filasP.length);
  }

  if (filasL.length > 0) {
    shL.getRange(2, 1, filasL.length, 1).setNumberFormat('@');
    shL.getRange(2, 6, filasL.length, 2).setNumberFormat('@');
    shL.getRange(2, 1, filasL.length, HEADERS_LOTES.length).setValues(filasL);
    formatearFilasLotes_(shL, 2, filasL.length);
  }

  actualizarFiltro_(shP, HEADERS_PRODUCTOS.length);
  actualizarFiltro_(shL, HEADERS_LOTES.length);
  SpreadsheetApp.flush();

  return {
    ok: true,
    sheetUrl: ss.getUrl(),
    sheetName: ss.getName(),
    productosEscritos: filasP.length,
    lotesEscritos: filasL.length
  };
}

/* ================= MOVIMIENTOS DE STOCK AUTOMÁTICOS (Ventas, Anulaciones, Mermas, Compras) ================= */

function aplicarMovimientos_(ss, movimientos) {
  var tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);
  var shM = ss.getSheetByName(HOJA_MOVIMIENTOS);
  var aplicados = 0;
  var logs = [];

  for (var i = 0; i < (movimientos || []).length; i++) {
    var mov = movimientos[i];
    if (!mov) continue;
    var tipo = String(mov.tipo || 'delta');
    var prodId = String(mov.productId || '').trim();
    var barcode = normalizarCodigoTexto_(mov.barcode);
    var nombre = String(mov.name || '').trim();
    var motivo = String(mov.motivo || 'Movimiento de caja');
    var fechaTxt = mov.fecha
      ? Utilities.formatDate(new Date(mov.fecha), tz, 'yyyy-MM-dd HH:mm:ss')
      : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    if (tipo === 'upsertNuevo') {
      var yaExiste = buscarProductoEnHoja_(shP, prodId, barcode, '');
      if (!yaExiste) {
        agregarProductoNuevoEnHoja_(ss, mov);
        aplicados++;
      }
      continue;
    }

    var found = buscarProductoEnHoja_(shP, prodId, barcode, '');
    if (!found) {
      // Si el producto todavía no estaba en la hoja, lo agregamos con su estado actual
      var rowAgregada = agregarProductoNuevoEnHoja_(ss, mov);
      if (rowAgregada) {
        aplicados++;
        if (tipo === 'delta' && Number(mov.delta)) {
          logs.push([fechaTxt, barcode, nombre, redondear3_(mov.delta), redondear3_(mov.stockActual || 0), motivo]);
        }
      }
      continue;
    }

    var rowNum = found.row;
    var idFinal = found.id || prodId;
    var usaLotesEnHoja = esSi_(shP.getRange(rowNum, 9).getValue());

    if (tipo === 'agregarLote') {
      var lote = mov.lote || {};
      var cant = aNumero_(lote.qty || mov.delta || 0);
      if (cant <= 0) continue;

      if (usaLotesEnHoja || mov.hasLots || lote.expiryDate) {
        if (!usaLotesEnHoja) {
          shP.getRange(rowNum, 9).setValue('Sí');
          shP.getRange(rowNum, 6).setFormula(formulaStockLotes_(rowNum));
        }
        var nextL = shL.getLastRow() + 1;
        shL.getRange(nextL, 1).setNumberFormat('@');
        shL.getRange(nextL, 6, 1, 2).setNumberFormat('@');
        shL.getRange(nextL, 1, 1, HEADERS_LOTES.length).setValues([[
          found.barcode || barcode,
          found.name || nombre,
          redondear3_(cant),
          lote.expiryDate || '',
          '',
          idFinal,
          String(lote.id || '')
        ]]);
        formatearFilasLotes_(shL, nextL, 1);
        var nuevoStockL = sumarLotesProducto_(shL, idFinal);
        actualizarVencimientoProximoProducto_(ss, rowNum, idFinal);
        logs.push([fechaTxt, found.barcode || barcode, found.name || nombre, redondear3_(cant), redondear3_(nuevoStockL), motivo]);
      } else {
        var stActual = aNumero_(shP.getRange(rowNum, 6).getValue());
        var stNuevo = Math.max(0, redondear3_(stActual + cant));
        shP.getRange(rowNum, 6).setValue(stNuevo);
        logs.push([fechaTxt, found.barcode || barcode, found.name || nombre, redondear3_(cant), stNuevo, motivo]);
      }
      aplicados++;
      continue;
    }

    // tipo === 'delta' (venta en caja, anulación, devolución, merma)
    var delta = aNumero_(mov.delta);
    if (!delta) continue;

    var tieneFilasLotes = obtenerFilasLotesProducto_(shL, idFinal, tz).length > 0;

    if (usaLotesEnHoja || tieneFilasLotes) {
      var stockResult = aplicarDeltaEnLotes_(ss, shP, shL, rowNum, idFinal, found.barcode || barcode, found.name || nombre, delta, tz);
      logs.push([fechaTxt, found.barcode || barcode, found.name || nombre, redondear3_(delta), redondear3_(stockResult), motivo]);
    } else {
      var curStock = aNumero_(shP.getRange(rowNum, 6).getValue());
      var nextStock = Math.max(0, redondear3_(curStock + delta));
      shP.getRange(rowNum, 6).setValue(nextStock);
      logs.push([fechaTxt, found.barcode || barcode, found.name || nombre, redondear3_(delta), nextStock, motivo]);
    }
    aplicados++;
  }

  if (logs.length > 0) {
    registrarMovimientos_(shM, logs);
  }

  SpreadsheetApp.flush();

  return {
    ok: true,
    aplicados: aplicados,
    sheetUrl: ss.getUrl()
  };
}

function aplicarDeltaEnLotes_(ss, shP, shL, prodRowNum, prodId, barcode, prodName, delta, tz) {
  var filas = obtenerFilasLotesProducto_(shL, prodId, tz);

  if (delta < 0) {
    // Descuento FEFO: primero los lotes con vencimiento más próximo (sin vencimiento al final)
    filas.sort(compararLotesFecha_);
    var restante = Math.abs(delta);
    var filasABorrar = [];

    for (var i = 0; i < filas.length; i++) {
      if (restante <= 0.0001) break;
      var f = filas[i];
      var quitar = Math.min(f.qty, restante);
      f.qty = redondear3_(f.qty - quitar);
      restante = redondear3_(restante - quitar);

      if (f.qty <= 0.0001) {
        filasABorrar.push(f.row);
      } else {
        shL.getRange(f.row, 3).setValue(f.qty);
      }
    }

    // Borrar de abajo hacia arriba para no desplazar índices
    filasABorrar.sort(function (a, b) { return b - a; });
    for (var d = 0; d < filasABorrar.length; d++) {
      shL.deleteRow(filasABorrar[d]);
    }
  } else if (delta > 0) {
    // Devolución / anulación: sumamos al lote que vence más lejos (igual que la app)
    var conFecha = filas.filter(function (f) { return Boolean(f.expiryDate); });
    var destino = null;
    if (conFecha.length > 0) {
      conFecha.sort(function (a, b) { return a.expiryDate > b.expiryDate ? -1 : (a.expiryDate < b.expiryDate ? 1 : 0); });
      destino = conFecha[0];
    } else if (filas.length > 0) {
      destino = filas[0];
    }

    if (destino) {
      shL.getRange(destino.row, 3).setValue(redondear3_(destino.qty + delta));
    } else {
      var nextL = shL.getLastRow() + 1;
      shL.getRange(nextL, 1).setNumberFormat('@');
      shL.getRange(nextL, 6, 1, 2).setNumberFormat('@');
      shL.getRange(nextL, 1, 1, HEADERS_LOTES.length).setValues([[
        barcode, prodName, redondear3_(delta), '', '', prodId, ''
      ]]);
      formatearFilasLotes_(shL, nextL, 1);
    }
  }

  // Asegurar que la fila de Productos mantenga su fórmula SUMIF y vencimiento próximo
  if (!esSi_(shP.getRange(prodRowNum, 9).getValue())) {
    shP.getRange(prodRowNum, 9).setValue('Sí');
  }
  if (!shP.getRange(prodRowNum, 6).getFormula()) {
    shP.getRange(prodRowNum, 6).setFormula(formulaStockLotes_(prodRowNum));
  }
  actualizarVencimientoProximoProducto_(ss, prodRowNum, prodId);
  return sumarLotesProducto_(shL, prodId);
}

/* ================= CONFIRMACIÓN TRAS IMPORTAR EN LA APP ================= */

function confirmarImportacion_(ss, body) {
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);

  // 1) Escribir IDs generados para productos nuevos creados en Sheets
  var nuevosP = body.nuevosIdsProductos || [];
  var lastP = shP.getLastRow();
  for (var i = 0; i < nuevosP.length; i++) {
    var np = nuevosP[i];
    if (!np || !np.id || !np.fila || np.fila < 2 || np.fila > lastP) continue;
    var curName = String(shP.getRange(np.fila, 2).getValue() || '').trim();
    if (!np.name || curName === String(np.name).trim()) {
      shP.getRange(np.fila, 12).setNumberFormat('@').setValue(String(np.id));
    }
  }

  // 2) Escribir IDs generados para lotes nuevos creados en Sheets
  var nuevosL = body.nuevosIdsLotes || [];
  var lastL = shL.getLastRow();
  for (var j = 0; j < nuevosL.length; j++) {
    var nl = nuevosL[j];
    if (!nl || !nl.fila || nl.fila < 2 || nl.fila > lastL) continue;
    if (nl.productId) shL.getRange(nl.fila, 6).setNumberFormat('@').setValue(String(nl.productId));
    if (nl.lotId) shL.getRange(nl.fila, 7).setNumberFormat('@').setValue(String(nl.lotId));
    if (nl.barcode && !String(shL.getRange(nl.fila, 1).getValue() || '').trim()) {
      shL.getRange(nl.fila, 1).setNumberFormat('@').setValue(String(nl.barcode));
    }
    if (nl.productName && !String(shL.getRange(nl.fila, 2).getValue() || '').trim()) {
      shL.getRange(nl.fila, 2).setValue(String(nl.productName));
    }
  }

  // 3) Restaurar fórmulas SUMIF y vencimientos próximos donde corresponda
  recalcularFormulasYVencimientos_(ss);

  // 4) Limpiar marca "Editado en Sheets"
  if (body.limpiarEditados !== false) {
    if (shP.getLastRow() >= 2) {
      shP.getRange(2, 11, shP.getLastRow() - 1, 1).clearContent();
    }
    if (shL.getLastRow() >= 2) {
      shL.getRange(2, 5, shL.getLastRow() - 1, 1).clearContent();
    }
  }

  SpreadsheetApp.flush();
  return { ok: true };
}

/* ================= UTILIDADES DE HOJAS ================= */

function asegurarHojas_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  if (!shP) {
    // Si existe la hoja por defecto "Hoja 1" / "Sheet1" y está vacía, la renombramos
    var primera = ss.getSheets()[0];
    if (primera && primera.getLastRow() === 0 && ss.getSheets().length === 1) {
      primera.setName(HOJA_PRODUCTOS);
      shP = primera;
    } else {
      shP = ss.insertSheet(HOJA_PRODUCTOS);
    }
  }
  asegurarEncabezado_(shP, HEADERS_PRODUCTOS, '#1F2937');

  var shL = ss.getSheetByName(HOJA_LOTES);
  if (!shL) shL = ss.insertSheet(HOJA_LOTES);
  asegurarEncabezado_(shL, HEADERS_LOTES, '#14532D');

  var shM = ss.getSheetByName(HOJA_MOVIMIENTOS);
  if (!shM) shM = ss.insertSheet(HOJA_MOVIMIENTOS);
  asegurarEncabezado_(shM, HEADERS_MOVIMIENTOS, '#374151');

  return ss;
}

function asegurarEncabezado_(sheet, headers, bgColor) {
  var necesita = sheet.getLastRow() === 0;
  if (!necesita) {
    var actual = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    if (String(actual[0] || '').trim() !== headers[0]) necesita = true;
  }
  if (necesita) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  var r = sheet.getRange(1, 1, 1, headers.length);
  r.setFontWeight('bold')
    .setBackground(bgColor)
    .setFontColor('#FFFFFF')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 30);
  sheet.setFrozenRows(1);

  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, Math.max(2, sheet.getLastRow()), headers.length).createFilter();
  }
}

function limpiarFilasDatos_(sheet, numCols) {
  var last = sheet.getLastRow();
  if (last >= 2) {
    sheet.getRange(2, 1, last - 1, numCols).clearContent();
  }
}

function formatearFilasProductos_(shP, startRow, numRows) {
  if (numRows <= 0) return;
  shP.getRange(startRow, 1, numRows, 1).setNumberFormat('@');
  shP.getRange(startRow, 4, numRows, 2).setNumberFormat('#,##0.00');
  shP.getRange(startRow, 6, numRows, 2).setNumberFormat('0.###');
  shP.getRange(startRow, 8, numRows, 1).setNumberFormat('yyyy-mm-dd');
  shP.getRange(startRow, 11, numRows, 2).setFontColor('#9CA3AF').setFontSize(9);

  var reglaSiNo = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Sí', 'No'], true)
    .setAllowInvalid(true)
    .build();
  shP.getRange(startRow, 9, numRows, 2).setDataValidation(reglaSiNo);
}

function formatearFilasLotes_(shL, startRow, numRows) {
  if (numRows <= 0) return;
  shL.getRange(startRow, 1, numRows, 1).setNumberFormat('@');
  shL.getRange(startRow, 3, numRows, 1).setNumberFormat('0.###');
  shL.getRange(startRow, 4, numRows, 1).setNumberFormat('yyyy-mm-dd');
  shL.getRange(startRow, 5, numRows, 3).setFontColor('#9CA3AF').setFontSize(9);
}

function agregarProductoNuevoEnHoja_(ss, p) {
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);
  var nextP = shP.getLastRow() + 1;
  var usaLotes = Boolean(p.hasLots);
  var lotes = usaLotes ? (p.lots || []).filter(function (l) { return l && Number(l.qty) > 0.0001; }) : [];
  lotes.sort(compararLotesFecha_);

  var vtoMostrar = '';
  if (usaLotes) {
    for (var i = 0; i < lotes.length; i++) {
      if (lotes[i].expiryDate) { vtoMostrar = lotes[i].expiryDate; break; }
    }
  } else {
    vtoMostrar = p.expiryDate || '';
  }

  shP.getRange(nextP, 1).setNumberFormat('@');
  shP.getRange(nextP, 12).setNumberFormat('@');
  shP.getRange(nextP, 1, 1, HEADERS_PRODUCTOS.length).setValues([[
    String(p.barcode || ''),
    String(p.name || ''),
    String(p.category || ''),
    redondear2_(p.cost || 0),
    redondear2_(p.price || 0),
    usaLotes ? '' : redondear3_(p.stockActual !== undefined ? p.stockActual : (p.stock || 0)),
    redondear3_(p.minStock !== undefined && p.minStock !== null ? p.minStock : 5),
    vtoMostrar,
    usaLotes ? 'Sí' : 'No',
    p.soldByWeight ? 'Sí' : 'No',
    '',
    String(p.productId || p.id || '')
  ]]);
  if (usaLotes) {
    shP.getRange(nextP, 6).setFormula(formulaStockLotes_(nextP));
  }
  formatearFilasProductos_(shP, nextP, 1);

  if (usaLotes && lotes.length > 0) {
    var startL = shL.getLastRow() + 1;
    var rowsL = lotes.map(function (lt) {
      return [
        String(p.barcode || ''),
        String(p.name || ''),
        redondear3_(lt.qty),
        lt.expiryDate || '',
        '',
        String(p.productId || p.id || ''),
        String(lt.id || '')
      ];
    });
    shL.getRange(startL, 1, rowsL.length, 1).setNumberFormat('@');
    shL.getRange(startL, 6, rowsL.length, 2).setNumberFormat('@');
    shL.getRange(startL, 1, rowsL.length, HEADERS_LOTES.length).setValues(rowsL);
    formatearFilasLotes_(shL, startL, rowsL.length);
  }
  return nextP;
}

function recalcularFormulasYVencimientos_(ss) {
  var tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);
  var lastP = shP.getLastRow();
  if (lastP < 2) return;

  // Mapear vencimiento más próximo por ID Producto desde Lotes
  var minExpByProd = {};
  var hasLotsByProd = {};
  var lastL = shL.getLastRow();
  if (lastL >= 2) {
    var valsL = shL.getRange(2, 1, lastL - 1, HEADERS_LOTES.length).getValues();
    for (var j = 0; j < valsL.length; j++) {
      var idP = String(valsL[j][5] || '').trim();
      var qty = aNumero_(valsL[j][2]);
      if (!idP || qty <= 0.0001) continue;
      hasLotsByProd[idP] = true;
      var exp = normalizarFecha_(valsL[j][3], tz);
      if (exp && (!minExpByProd[idP] || exp < minExpByProd[idP])) {
        minExpByProd[idP] = exp;
      }
    }
  }

  var valsP = shP.getRange(2, 1, lastP - 1, HEADERS_PRODUCTOS.length).getValues();
  var formsP = shP.getRange(2, 6, lastP - 1, 1).getFormulas();
  for (var i = 0; i < valsP.length; i++) {
    var rowNum = i + 2;
    var id = String(valsP[i][11] || '').trim();
    if (!id) continue;
    var usaLotes = esSi_(valsP[i][8]) || Boolean(hasLotsByProd[id]);
    if (usaLotes) {
      if (!esSi_(valsP[i][8])) shP.getRange(rowNum, 9).setValue('Sí');
      if (!formsP[i][0]) shP.getRange(rowNum, 6).setFormula(formulaStockLotes_(rowNum));
      shP.getRange(rowNum, 8).setValue(minExpByProd[id] || '');
    }
  }
}

function actualizarVencimientoProximoProducto_(ss, prodRowNum, prodId) {
  var tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  var shP = ss.getSheetByName(HOJA_PRODUCTOS);
  var shL = ss.getSheetByName(HOJA_LOTES);
  var filas = obtenerFilasLotesProducto_(shL, prodId, tz);
  var minExp = '';
  for (var i = 0; i < filas.length; i++) {
    if (filas[i].qty > 0.0001 && filas[i].expiryDate) {
      if (!minExp || filas[i].expiryDate < minExp) minExp = filas[i].expiryDate;
    }
  }
  shP.getRange(prodRowNum, 8).setValue(minExp);
}

function buscarProductoEnHoja_(shP, prodId, barcode, name) {
  var last = shP.getLastRow();
  if (last < 2) return null;
  var vals = shP.getRange(2, 1, last - 1, HEADERS_PRODUCTOS.length).getValues();
  var keyCod = codeKey_(barcode);
  var keyNom = String(name || '').trim().toLowerCase();

  // 1) Coincidencia exacta por ID
  if (prodId) {
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][11] || '').trim() === prodId) {
        return { row: i + 2, id: prodId, barcode: normalizarCodigoTexto_(vals[i][0]), name: String(vals[i][1] || '').trim() };
      }
    }
  }
  // 2) Coincidencia por código de barras
  if (keyCod) {
    for (var j = 0; j < vals.length; j++) {
      if (codeKey_(vals[j][0]) === keyCod) {
        return { row: j + 2, id: String(vals[j][11] || '').trim(), barcode: normalizarCodigoTexto_(vals[j][0]), name: String(vals[j][1] || '').trim() };
      }
    }
  }
  // 3) Coincidencia por nombre exacto
  if (keyNom) {
    for (var k = 0; k < vals.length; k++) {
      if (String(vals[k][1] || '').trim().toLowerCase() === keyNom) {
        return { row: k + 2, id: String(vals[k][11] || '').trim(), barcode: normalizarCodigoTexto_(vals[k][0]), name: String(vals[k][1] || '').trim() };
      }
    }
  }
  return null;
}

function obtenerFilasLotesProducto_(shL, prodId, tz) {
  var res = [];
  var last = shL.getLastRow();
  if (last < 2 || !prodId) return res;
  var vals = shL.getRange(2, 1, last - 1, HEADERS_LOTES.length).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][5] || '').trim() === prodId) {
      res.push({
        row: i + 2,
        qty: aNumero_(vals[i][2]),
        expiryDate: normalizarFecha_(vals[i][3], tz),
        lotId: String(vals[i][6] || '').trim()
      });
    }
  }
  return res;
}

function sumarLotesProducto_(shL, prodId) {
  var last = shL.getLastRow();
  if (last < 2 || !prodId) return 0;
  var vals = shL.getRange(2, 3, last - 1, 4).getValues(); // cols C..F
  var total = 0;
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][3] || '').trim() === prodId) {
      total += aNumero_(vals[i][0]);
    }
  }
  return redondear3_(total);
}

function registrarMovimientos_(shM, logs) {
  if (!logs || !logs.length) return;
  // Insertamos arriba (fila 2) para ver los movimientos más recientes primero
  if (shM.getMaxRows() < 2) shM.insertRowAfter(1);
  shM.insertRowsBefore(2, logs.length);
  shM.getRange(2, 2, logs.length, 1).setNumberFormat('@');
  shM.getRange(2, 4, logs.length, 2).setNumberFormat('0.###');
  shM.getRange(2, 1, logs.length, HEADERS_MOVIMIENTOS.length).setValues(logs.slice().reverse());

  // Mantener liviana la hoja de movimientos (últimos MAX_MOVIMIENTOS)
  var last = shM.getLastRow();
  if (last > MAX_MOVIMIENTOS + 1) {
    shM.deleteRows(MAX_MOVIMIENTOS + 2, last - (MAX_MOVIMIENTOS + 1));
  }
}

function actualizarFiltro_(sheet, numCols) {
  try {
    var flt = sheet.getFilter();
    if (flt) flt.remove();
    var last = Math.max(2, sheet.getLastRow());
    sheet.getRange(1, 1, last, numCols).createFilter();
  } catch (err) {}
}

function formulaStockLotes_(rowNum) {
  return '=SUMIF(' + HOJA_LOTES + '!$F$2:$F, L' + rowNum + ', ' + HOJA_LOTES + '!$C$2:$C)';
}

/* ================= HELPERS DE FORMATO Y NORMALIZACIÓN ================= */

function compararLotesFecha_(a, b) {
  var ea = a && a.expiryDate ? String(a.expiryDate) : '';
  var eb = b && b.expiryDate ? String(b.expiryDate) : '';
  if (!ea && !eb) return 0;
  if (!ea) return 1;
  if (!eb) return -1;
  return ea < eb ? -1 : (ea > eb ? 1 : 0);
}

function normalizarCodigoTexto_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'number') return String(Math.round(v));
  return String(v).trim();
}

function codeKey_(c) {
  var s = normalizarCodigoTexto_(c).replace(/[\s\u0000-\u001f\u007f-\u009f\u200b-\u200d\ufeff]/g, '').toUpperCase();
  return /^\d+$/.test(s) ? s.replace(/^0+/, '') : s;
}

function esSi_(v) {
  if (v === true) return true;
  var s = String(v || '').trim().toLowerCase();
  return s === 'sí' || s === 'si' || s === 'true' || s === '1' || s === 'x' || s === 'yes';
}

function aNumero_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  var s = String(v || '').trim();
  if (!s) return 0;
  s = s.replace(/\$/g, '').replace(/\s+/g, '');
  // Si tiene punto y coma (ej: 1.250,50), quitar miles y pasar coma a punto
  if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (s.indexOf(',') >= 0) {
    s = s.replace(',', '.');
  }
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function normalizarFecha_(v, tz) {
  if (v === null || v === undefined || v === '') return null;
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, tz || 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
  }
  var s = String(v).trim();
  if (!s) return null;
  // YYYY-MM-DD
  var mIso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (mIso) {
    return mIso[1] + '-' + pad2_(mIso[2]) + '-' + pad2_(mIso[3]);
  }
  // DD/MM/YYYY o DD-MM-YYYY
  var mLat = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (mLat) {
    var anio = mLat[3].length === 2 ? ('20' + mLat[3]) : mLat[3];
    return anio + '-' + pad2_(mLat[2]) + '-' + pad2_(mLat[1]);
  }
  return null;
}

function pad2_(n) {
  var s = String(parseInt(n, 10) || 0);
  return s.length < 2 ? '0' + s : s;
}

function redondear2_(n) { return Math.round((Number(n) || 0) * 100) / 100; }
function redondear3_(n) { return Math.round((Number(n) || 0) * 1000) / 1000; }

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
