/*************************************************************
 *  CAJA DESPENSA — Código.gs completo (unificado)
 *
 *  Incluye:
 *   1) Sincronización en la nube (pestaña "data", igual que antes)
 *   2) Lector de facturas con foto usando Gemini (igual que antes)
 *   3) Planilla editable de Stock, Precios, Costos y Vencimientos
 *      por Lote (pestañas nuevas "Productos", "Lotes" y "Movimientos")
 *
 *  Cómo actualizar tu planilla actual (no perdés nada ni cambia el link):
 *   1) Abrí tu Google Sheets actual → Extensiones → Apps Script.
 *   2) Borrá todo lo que tenías en Código.gs y pegá TODO este archivo.
 *      (Tu propiedad GEMINI_KEY queda guardada, no hace falta cargarla de nuevo.)
 *   3) Guardar (Ctrl+S o disquete).
 *   4) Implementar → Administrar implementaciones → ✏️ (lápiz) →
 *      Versión: "Nueva versión" → Implementar.
 *   5) Volvé a la hoja de Google Sheets, recargala (F5) y usá el menú
 *      "🏪 Despensa → Llenar Productos y Lotes desde la copia actual"
 *      (o desde la app: Productos → Planilla de Stock y Precios → Subir inventario).
 *************************************************************/

const SECRET = 'despensamym'; // misma clave que SYNC_SECRET del HTML
const SHEET_NAME = 'data';
const KEYS = ['products','sales','sessions','customers','users','payments','suppliers','purchases','combos','customerPayments','mermas'];
const CHUNK_SIZE = 40000; // bien por debajo del límite de 50.000 caracteres por celda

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


const HOJA_INGRESOS_MP = 'IngresosMP';
const MAX_INGRESOS_MP = 300;

const HEADERS_INGRESOS_MP = [
  'ID',                // A (1)
  'Fecha',             // B (2) -> ISO 8601
  'Monto',             // C (3) -> número
  'Pagador',           // D (4)
  'Medio',             // E (5) -> Transferencia / QR / Tarjeta
  'Origen',            // F (6) -> API MP / Celular / Gmail
  'Detalle'            // G (7)
];


/* ================= ENDPOINTS WEB APP (doGet / doPost) ================= */

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const key = params.key || '';
  if (key !== SECRET) {
    return jsonOut({ ok: false, error: 'unauthorized', donde: 'doGet', claveRecibida: key ? 'otra' : 'vacia' });
  }

  const action = String(params.action || '');

  // Endpoints de avisos de ingresos de Mercado Pago (API + Celular MacroDroid + Gmail)
  if (action === 'pagosMP') {
    try {
      return jsonOut(obtenerPagosMP_());
    } catch (err) {
      return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
    }
  }

  if (action === 'notificacionMP') {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(15000);
      return jsonOut(registrarNotificacionMP_(params));
    } catch (err) {
      return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
    } finally {
      try { lock.releaseLock(); } catch (e2) {}
    }
  }

  // Endpoints de la planilla editable (Productos / Lotes / Movimientos)
  if (action === 'ping') {
    try {
      const ss = asegurarHojas_();
      const shP = ss.getSheetByName(HOJA_PRODUCTOS);
      const shL = ss.getSheetByName(HOJA_LOTES);
      const lastP = shP.getLastRow();
      let editados = 0;
      if (lastP >= 2) {
        const colEdit = shP.getRange(2, 11, lastP - 1, 1).getValues();
        for (let i = 0; i < colEdit.length; i++) {
          if (String(colEdit[i][0] || '').trim()) editados++;
        }
      }
      return jsonOut({
        ok: true,
        sheetUrl: ss.getUrl(),
        sheetName: ss.getName(),
        productosCount: Math.max(0, lastP - 1),
        lotesCount: Math.max(0, shL.getLastRow() - 1),
        editadosCount: editados
      });
    } catch (err) {
      return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
    }
  }

  if (action === 'leerTodo') {
    try {
      const ss = asegurarHojas_();
      return jsonOut(leerTodo_(ss));
    } catch (err) {
      return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
    }
  }

  // Comportamiento original: devolver todos los datos de la pestaña "data"
  return jsonOut(leerDatosDesdeData_());
}

function doPost(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  let body = {};
  const rawContents = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '';
  if (rawContents) {
    try {
      body = JSON.parse(rawContents);
    } catch (err) {
      // Si viene desde MacroDroid sin JSON válido (por ej. parámetros en URL), seguimos con params
      if (String(params.action || '') === 'notificacionMP') {
        body = params;
      } else {
        return jsonOut({ ok: false, error: 'json inválido' });
      }
    }
  } else if (params && Object.keys(params).length) {
    body = params;
  }

  // La clave puede venir en el cuerpo o en la dirección (?key=...)
  const key = (body && body.key) || params.key || '';
  if (key !== SECRET) {
    return jsonOut({ ok: false, error: 'unauthorized', donde: 'doPost', claveRecibida: key ? 'otra' : 'vacia' });
  }

  const action = (body && body.action) || params.action || '';

  // Lector de facturas con foto: va ANTES de pedir lock o tocar hojas
  if (action === 'leerFactura') {
    return leerFacturaConGemini(body);
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (lockErr) {
    return jsonOut({ ok: false, error: 'La planilla está ocupada, reintentá en unos segundos.' });
  }

  try {
    // Avisos de ingresos de Mercado Pago (desde celular Android / MacroDroid o prueba)
    if (action === 'notificacionMP') {
      return jsonOut(registrarNotificacionMP_({
        titulo: body.titulo || params.titulo || '',
        texto: body.texto || params.texto || '',
        app: body.app || params.app || 'Mercado Pago',
        monto: body.monto || params.monto || '',
        pagador: body.pagador || params.pagador || ''
      }));
    }
    if (action === 'probarPagoMP') {
      const montoPrueba = aNumero_(body.monto) || 1500;
      const ingreso = {
        id: 'test_' + new Date().getTime(),
        fecha: new Date().toISOString(),
        monto: redondear2_(montoPrueba),
        pagador: 'Cliente de prueba',
        medio: 'Transferencia (prueba)',
        origen: 'Prueba',
        detalle: 'Aviso de prueba enviado desde Caja Despensa'
      };
      guardarIngresoMPEnHoja_(ingreso);
      return jsonOut({ ok: true, ingreso: ingreso });
    }

    // Acciones de la planilla editable de Stock, Precios y Lotes
    if (action === 'exportarTodo') {
      const ss = asegurarHojas_();
      return jsonOut(exportarTodo_(ss, body.products || []));
    }
    if (action === 'aplicarMovimientos') {
      const ss = asegurarHojas_();
      return jsonOut(aplicarMovimientos_(ss, body.movimientos || []));
    }
    if (action === 'confirmarImportacion') {
      const ss = asegurarHojas_();
      return jsonOut(confirmarImportacion_(ss, body));
    }

    // Comportamiento original: guardar copia completa en la pestaña "data"
    const sheet = getSheet_();
    sheet.clear();
    let row = 1;
    KEYS.forEach(function(k) {
      const json = JSON.stringify(body[k] || []);
      const chunks = [];
      for (let i = 0; i < json.length; i += CHUNK_SIZE) {
        chunks.push(json.slice(i, i + CHUNK_SIZE));
      }
      if (chunks.length === 0) chunks.push('[]');
      chunks.forEach(function(chunk, idx) {
        sheet.getRange(row, 1).setValue(k + '__' + idx);
        sheet.getRange(row, 2).setValue(chunk);
        row++;
      });
    });
    sheet.getRange(row, 1).setValue('updatedAt');
    sheet.getRange(row, 2).setValue(body.updatedAt || new Date().toISOString());
    return jsonOut({ ok: true });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

function leerDatosDesdeData_() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  const result = {};
  KEYS.forEach(function(k) { result[k] = []; });
  if (lastRow < 1) return result;

  const values = sheet.getRange(1, 1, lastRow, 2).getValues();
  const chunksByKey = {};
  values.forEach(function(r) {
    const label = r[0];
    if (!label || typeof label !== 'string') return;
    const m = label.match(/^(.*)__(\d+)$/);
    if (!m) return;
    const k = m[1], idx = parseInt(m[2], 10);
    if (!chunksByKey[k]) chunksByKey[k] = [];
    chunksByKey[k][idx] = r[1];
  });
  KEYS.forEach(function(k) {
    const parts = chunksByKey[k] || [];
    const json = parts.join('');
    try {
      result[k] = json ? JSON.parse(json) : [];
    } catch (err) {
      result[k] = [];
    }
  });
  return result;
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  return sheet;
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


/*************************************************************
 *  MENÚ Y TRIGGER DE LA PLANILLA DE STOCK, PRECIOS Y LOTES
 *************************************************************/

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏪 Despensa')
    .addItem('Preparar hojas (Productos, Lotes, Movimientos)', 'menuPrepararHojas')
    .addItem('Llenar Productos y Lotes desde la copia actual (data)', 'menuPoblarDesdeData')
    .addItem('Recalcular fórmulas de Stock y Vencimientos', 'menuRecalcularLotes')
    .addItem('Ver estado de la planilla', 'menuVerEstado')
    .addToUi();
}

function menuPrepararHojas() {
  asegurarHojas_();
  SpreadsheetApp.getUi().alert(
    'Listo. Se prepararon las pestañas "' + HOJA_PRODUCTOS + '", "' + HOJA_LOTES + '" y "' + HOJA_MOVIMIENTOS + '".\n\n' +
    'Podés llenarlas usando el menú "Llenar Productos y Lotes desde la copia actual (data)" o desde la app.'
  );
}

function menuPoblarDesdeData() {
  const ui = SpreadsheetApp.getUi();
  const ss = asegurarHojas_();
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  if (shP.getLastRow() >= 2) {
    const resp = ui.alert(
      'Reemplazar Productos y Lotes',
      'Esto va a cargar en las pestañas "Productos" y "Lotes" el inventario guardado actualmente en "data".\n\n¿Continuar?',
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) return;
  }
  const datos = leerDatosDesdeData_();
  const out = exportarTodo_(ss, datos.products || []);
  ui.alert('Listo: se cargaron ' + out.productosEscritos + ' productos y ' + out.lotesEscritos + ' lotes.');
}

function menuRecalcularLotes() {
  const ss = asegurarHojas_();
  recalcularFormulasYVencimientos_(ss);
  SpreadsheetApp.getUi().alert('Fórmulas de stock y vencimientos más próximos actualizados.');
}

function menuVerEstado() {
  const ss = asegurarHojas_();
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);
  const cantP = Math.max(0, shP.getLastRow() - 1);
  const cantL = Math.max(0, shL.getLastRow() - 1);
  SpreadsheetApp.getUi().alert(
    'Planilla: ' + ss.getName() + '\n' +
    'Productos: ' + cantP + '\n' +
    'Lotes activos: ' + cantL + '\n\n' +
    'Clave (SECRET): ' + SECRET
  );
}

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const name = sheet.getName();
    const row = e.range.getRow();
    const col = e.range.getColumn();
    if (row < 2) return;

    const tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
    const ahora = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    if (name === HOJA_PRODUCTOS && col >= 1 && col <= 10) {
      sheet.getRange(row, 11).setValue(ahora);
      if (col === 9) {
        const usaLotes = esSi_(sheet.getRange(row, 9).getValue());
        const prodId = String(sheet.getRange(row, 12).getValue() || '').trim();
        if (usaLotes && prodId) {
          sheet.getRange(row, 6).setFormula(formulaStockLotes_(row));
        }
      }
      return;
    }

    if (name === HOJA_LOTES && col >= 1 && col <= 4) {
      sheet.getRange(row, 5).setValue(ahora);
      const ss = sheet.getParent();
      const shP = ss.getSheetByName(HOJA_PRODUCTOS);
      if (!shP) return;

      let idProd = String(sheet.getRange(row, 6).getValue() || '').trim();
      const codigo = String(sheet.getRange(row, 1).getValue() || '').trim();
      const prodNombre = String(sheet.getRange(row, 2).getValue() || '').trim();

      if (!idProd && (codigo || prodNombre)) {
        const found = buscarProductoEnHoja_(shP, '', codigo, prodNombre);
        if (found) {
          idProd = found.id;
          sheet.getRange(row, 6).setValue(idProd);
          if (!codigo && found.barcode) sheet.getRange(row, 1).setValue(found.barcode);
          if (!prodNombre && found.name) sheet.getRange(row, 2).setValue(found.name);
        }
      }

      if (idProd) {
        const prodRow = buscarProductoEnHoja_(shP, idProd, '', '');
        if (prodRow) {
          if (!esSi_(shP.getRange(prodRow.row, 9).getValue())) {
            shP.getRange(prodRow.row, 9).setValue('Sí');
          }
          const fStock = shP.getRange(prodRow.row, 6).getFormula();
          if (!fStock) {
            shP.getRange(prodRow.row, 6).setFormula(formulaStockLotes_(prodRow.row));
          }
          shP.getRange(prodRow.row, 11).setValue(ahora);
          actualizarVencimientoProximoProducto_(ss, prodRow.row, idProd);
        }
      }
    }
  } catch (err) {
    // Silencioso en onEdit simple
  }
}


/*************************************************************
 *  PLANILLA EDITABLE: LECTURA, EXPORTACIÓN Y MOVIMIENTOS
 *************************************************************/

function leerTodo_(ss) {
  const tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);

  const productos = [];
  const lastP = shP.getLastRow();
  if (lastP >= 2) {
    const rangeP = shP.getRange(2, 1, lastP - 1, HEADERS_PRODUCTOS.length);
    const valsP = rangeP.getValues();
    const formsP = rangeP.getFormulas();

    for (let i = 0; i < valsP.length; i++) {
      const r = valsP[i];
      const nombre = String(r[1] || '').trim();
      const id = String(r[11] || '').trim();
      const codigo = normalizarCodigoTexto_(r[0]);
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

  const lotes = [];
  const lastL = shL.getLastRow();
  if (lastL >= 2) {
    const valsL = shL.getRange(2, 1, lastL - 1, HEADERS_LOTES.length).getValues();
    for (let j = 0; j < valsL.length; j++) {
      const rl = valsL[j];
      const codL = normalizarCodigoTexto_(rl[0]);
      const nomL = String(rl[1] || '').trim();
      const qtyL = aNumero_(rl[2]);
      const expL = normalizarFecha_(rl[3], tz);
      const idProdL = String(rl[5] || '').trim();
      const idLotL = String(rl[6] || '').trim();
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

function exportarTodo_(ss, products) {
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);

  const activos = (products || []).filter(function (p) { return p && !p.deleted; });
  activos.sort(function (a, b) {
    const ca = String(a.category || '').toLowerCase();
    const cb = String(b.category || '').toLowerCase();
    if (ca !== cb) return ca < cb ? -1 : 1;
    const na = String(a.name || '').toLowerCase();
    const nb = String(b.name || '').toLowerCase();
    return na < nb ? -1 : (na > nb ? 1 : 0);
  });

  limpiarFilasDatos_(shP, HEADERS_PRODUCTOS.length);
  limpiarFilasDatos_(shL, HEADERS_LOTES.length);

  const filasP = [];
  const filasL = [];
  const filasConLotes = [];

  for (let i = 0; i < activos.length; i++) {
    const p = activos[i];
    const rowNum = i + 2;
    const usaLotes = Boolean(p.hasLots);
    const lotesProd = usaLotes ? (p.lots || []).filter(function (l) { return l && Number(l.qty) > 0.0001; }) : [];
    lotesProd.sort(compararLotesFecha_);

    let vtoMostrar = '';
    if (usaLotes) {
      filasConLotes.push(rowNum);
      for (let k = 0; k < lotesProd.length; k++) {
        if (lotesProd[k].expiryDate) { vtoMostrar = lotesProd[k].expiryDate; break; }
      }
      for (let m = 0; m < lotesProd.length; m++) {
        const lt = lotesProd[m];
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
    shP.getRange(2, 1, filasP.length, 1).setNumberFormat('@');
    shP.getRange(2, 12, filasP.length, 1).setNumberFormat('@');
    shP.getRange(2, 1, filasP.length, HEADERS_PRODUCTOS.length).setValues(filasP);

    for (let f = 0; f < filasConLotes.length; f++) {
      const rn = filasConLotes[f];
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

function aplicarMovimientos_(ss, movimientos) {
  const tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);
  const shM = ss.getSheetByName(HOJA_MOVIMIENTOS);
  let aplicados = 0;
  const logs = [];

  for (let i = 0; i < (movimientos || []).length; i++) {
    const mov = movimientos[i];
    if (!mov) continue;
    const tipo = String(mov.tipo || 'delta');
    const prodId = String(mov.productId || '').trim();
    const barcode = normalizarCodigoTexto_(mov.barcode);
    const nombre = String(mov.name || '').trim();
    const motivo = String(mov.motivo || 'Movimiento de caja');
    const fechaTxt = mov.fecha
      ? Utilities.formatDate(new Date(mov.fecha), tz, 'yyyy-MM-dd HH:mm:ss')
      : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    if (tipo === 'upsertNuevo') {
      const yaExiste = buscarProductoEnHoja_(shP, prodId, barcode, '');
      if (!yaExiste) {
        agregarProductoNuevoEnHoja_(ss, mov);
        aplicados++;
      }
      continue;
    }

    const found = buscarProductoEnHoja_(shP, prodId, barcode, '');
    if (!found) {
      const rowAgregada = agregarProductoNuevoEnHoja_(ss, mov);
      if (rowAgregada) {
        aplicados++;
        if (tipo === 'delta' && Number(mov.delta)) {
          logs.push([fechaTxt, barcode, nombre, redondear3_(mov.delta), redondear3_(mov.stockActual || 0), motivo]);
        }
      }
      continue;
    }

    const rowNum = found.row;
    const idFinal = found.id || prodId;
    const usaLotesEnHoja = esSi_(shP.getRange(rowNum, 9).getValue());

    if (tipo === 'agregarLote') {
      const lote = mov.lote || {};
      const cant = aNumero_(lote.qty || mov.delta || 0);
      if (cant <= 0) continue;

      if (usaLotesEnHoja || mov.hasLots || lote.expiryDate) {
        if (!usaLotesEnHoja) {
          shP.getRange(rowNum, 9).setValue('Sí');
          shP.getRange(rowNum, 6).setFormula(formulaStockLotes_(rowNum));
        }
        const nextL = shL.getLastRow() + 1;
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
        const nuevoStockL = sumarLotesProducto_(shL, idFinal);
        actualizarVencimientoProximoProducto_(ss, rowNum, idFinal);
        logs.push([fechaTxt, found.barcode || barcode, found.name || nombre, redondear3_(cant), redondear3_(nuevoStockL), motivo]);
      } else {
        const stActual = aNumero_(shP.getRange(rowNum, 6).getValue());
        const stNuevo = Math.max(0, redondear3_(stActual + cant));
        shP.getRange(rowNum, 6).setValue(stNuevo);
        logs.push([fechaTxt, found.barcode || barcode, found.name || nombre, redondear3_(cant), stNuevo, motivo]);
      }
      aplicados++;
      continue;
    }

    const delta = aNumero_(mov.delta);
    if (!delta) continue;

    const tieneFilasLotes = obtenerFilasLotesProducto_(shL, idFinal, tz).length > 0;

    if (usaLotesEnHoja || tieneFilasLotes) {
      const stockResult = aplicarDeltaEnLotes_(ss, shP, shL, rowNum, idFinal, found.barcode || barcode, found.name || nombre, delta, tz);
      logs.push([fechaTxt, found.barcode || barcode, found.name || nombre, redondear3_(delta), redondear3_(stockResult), motivo]);
    } else {
      const curStock = aNumero_(shP.getRange(rowNum, 6).getValue());
      const nextStock = Math.max(0, redondear3_(curStock + delta));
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
  const filas = obtenerFilasLotesProducto_(shL, prodId, tz);

  if (delta < 0) {
    // Descuento FEFO: primero los lotes con vencimiento más próximo (sin vencimiento al final)
    filas.sort(compararLotesFecha_);
    let restante = Math.abs(delta);
    const filasABorrar = [];

    for (let i = 0; i < filas.length; i++) {
      if (restante <= 0.0001) break;
      const f = filas[i];
      const quitar = Math.min(f.qty, restante);
      f.qty = redondear3_(f.qty - quitar);
      restante = redondear3_(restante - quitar);

      if (f.qty <= 0.0001) {
        filasABorrar.push(f.row);
      } else {
        shL.getRange(f.row, 3).setValue(f.qty);
      }
    }

    filasABorrar.sort(function (a, b) { return b - a; });
    for (let d = 0; d < filasABorrar.length; d++) {
      shL.deleteRow(filasABorrar[d]);
    }
  } else if (delta > 0) {
    // Devolución / anulación: sumamos al lote que vence más lejos (igual que la app)
    const conFecha = filas.filter(function (f) { return Boolean(f.expiryDate); });
    let destino = null;
    if (conFecha.length > 0) {
      conFecha.sort(function (a, b) { return a.expiryDate > b.expiryDate ? -1 : (a.expiryDate < b.expiryDate ? 1 : 0); });
      destino = conFecha[0];
    } else if (filas.length > 0) {
      destino = filas[0];
    }

    if (destino) {
      shL.getRange(destino.row, 3).setValue(redondear3_(destino.qty + delta));
    } else {
      const nextL = shL.getLastRow() + 1;
      shL.getRange(nextL, 1).setNumberFormat('@');
      shL.getRange(nextL, 6, 1, 2).setNumberFormat('@');
      shL.getRange(nextL, 1, 1, HEADERS_LOTES.length).setValues([[
        barcode, prodName, redondear3_(delta), '', '', prodId, ''
      ]]);
      formatearFilasLotes_(shL, nextL, 1);
    }
  }

  if (!esSi_(shP.getRange(prodRowNum, 9).getValue())) {
    shP.getRange(prodRowNum, 9).setValue('Sí');
  }
  if (!shP.getRange(prodRowNum, 6).getFormula()) {
    shP.getRange(prodRowNum, 6).setFormula(formulaStockLotes_(prodRowNum));
  }
  actualizarVencimientoProximoProducto_(ss, prodRowNum, prodId);
  return sumarLotesProducto_(shL, prodId);
}

function confirmarImportacion_(ss, body) {
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);

  const nuevosP = body.nuevosIdsProductos || [];
  const lastP = shP.getLastRow();
  for (let i = 0; i < nuevosP.length; i++) {
    const np = nuevosP[i];
    if (!np || !np.id || !np.fila || np.fila < 2 || np.fila > lastP) continue;
    const curName = String(shP.getRange(np.fila, 2).getValue() || '').trim();
    if (!np.name || curName === String(np.name).trim()) {
      shP.getRange(np.fila, 12).setNumberFormat('@').setValue(String(np.id));
    }
  }

  const nuevosL = body.nuevosIdsLotes || [];
  const lastL = shL.getLastRow();
  for (let j = 0; j < nuevosL.length; j++) {
    const nl = nuevosL[j];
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

  recalcularFormulasYVencimientos_(ss);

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

function asegurarHojas_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Nunca tocar ni renombrar la pestaña "data"
  let shP = ss.getSheetByName(HOJA_PRODUCTOS);
  if (!shP) {
    const primera = ss.getSheets()[0];
    if (primera && primera.getName() !== SHEET_NAME && primera.getLastRow() === 0 && ss.getSheets().length === 1) {
      primera.setName(HOJA_PRODUCTOS);
      shP = primera;
    } else {
      shP = ss.insertSheet(HOJA_PRODUCTOS);
    }
  }
  asegurarEncabezado_(shP, HEADERS_PRODUCTOS, '#1F2937');

  let shL = ss.getSheetByName(HOJA_LOTES);
  if (!shL) shL = ss.insertSheet(HOJA_LOTES);
  asegurarEncabezado_(shL, HEADERS_LOTES, '#14532D');

  let shM = ss.getSheetByName(HOJA_MOVIMIENTOS);
  if (!shM) shM = ss.insertSheet(HOJA_MOVIMIENTOS);
  asegurarEncabezado_(shM, HEADERS_MOVIMIENTOS, '#374151');

  return ss;
}

function asegurarEncabezado_(sheet, headers, bgColor) {
  let necesita = sheet.getLastRow() === 0;
  if (!necesita) {
    const actual = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    if (String(actual[0] || '').trim() !== headers[0]) necesita = true;
  }
  if (necesita) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  const r = sheet.getRange(1, 1, 1, headers.length);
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
  const last = sheet.getLastRow();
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

  const reglaSiNo = SpreadsheetApp.newDataValidation()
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
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);
  const nextP = shP.getLastRow() + 1;
  const usaLotes = Boolean(p.hasLots);
  const lotes = usaLotes ? (p.lots || []).filter(function (l) { return l && Number(l.qty) > 0.0001; }) : [];
  lotes.sort(compararLotesFecha_);

  let vtoMostrar = '';
  if (usaLotes) {
    for (let i = 0; i < lotes.length; i++) {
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
    const startL = shL.getLastRow() + 1;
    const rowsL = lotes.map(function (lt) {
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
  const tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);
  const lastP = shP.getLastRow();
  if (lastP < 2) return;

  const minExpByProd = {};
  const hasLotsByProd = {};
  const lastL = shL.getLastRow();
  if (lastL >= 2) {
    const valsL = shL.getRange(2, 1, lastL - 1, HEADERS_LOTES.length).getValues();
    for (let j = 0; j < valsL.length; j++) {
      const idP = String(valsL[j][5] || '').trim();
      const qty = aNumero_(valsL[j][2]);
      if (!idP || qty <= 0.0001) continue;
      hasLotsByProd[idP] = true;
      const exp = normalizarFecha_(valsL[j][3], tz);
      if (exp && (!minExpByProd[idP] || exp < minExpByProd[idP])) {
        minExpByProd[idP] = exp;
      }
    }
  }

  const valsP = shP.getRange(2, 1, lastP - 1, HEADERS_PRODUCTOS.length).getValues();
  const formsP = shP.getRange(2, 6, lastP - 1, 1).getFormulas();
  for (let i = 0; i < valsP.length; i++) {
    const rowNum = i + 2;
    const id = String(valsP[i][11] || '').trim();
    if (!id) continue;
    const usaLotes = esSi_(valsP[i][8]) || Boolean(hasLotsByProd[id]);
    if (usaLotes) {
      if (!esSi_(valsP[i][8])) shP.getRange(rowNum, 9).setValue('Sí');
      if (!formsP[i][0]) shP.getRange(rowNum, 6).setFormula(formulaStockLotes_(rowNum));
      shP.getRange(rowNum, 8).setValue(minExpByProd[id] || '');
    }
  }
}

function actualizarVencimientoProximoProducto_(ss, prodRowNum, prodId) {
  const tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  const shP = ss.getSheetByName(HOJA_PRODUCTOS);
  const shL = ss.getSheetByName(HOJA_LOTES);
  const filas = obtenerFilasLotesProducto_(shL, prodId, tz);
  let minExp = '';
  for (let i = 0; i < filas.length; i++) {
    if (filas[i].qty > 0.0001 && filas[i].expiryDate) {
      if (!minExp || filas[i].expiryDate < minExp) minExp = filas[i].expiryDate;
    }
  }
  shP.getRange(prodRowNum, 8).setValue(minExp);
}

function buscarProductoEnHoja_(shP, prodId, barcode, name) {
  const last = shP.getLastRow();
  if (last < 2) return null;
  const vals = shP.getRange(2, 1, last - 1, HEADERS_PRODUCTOS.length).getValues();
  const keyCod = codeKey_(barcode);
  const keyNom = String(name || '').trim().toLowerCase();

  if (prodId) {
    for (let i = 0; i < vals.length; i++) {
      if (String(vals[i][11] || '').trim() === prodId) {
        return { row: i + 2, id: prodId, barcode: normalizarCodigoTexto_(vals[i][0]), name: String(vals[i][1] || '').trim() };
      }
    }
  }
  if (keyCod) {
    for (let j = 0; j < vals.length; j++) {
      if (codeKey_(vals[j][0]) === keyCod) {
        return { row: j + 2, id: String(vals[j][11] || '').trim(), barcode: normalizarCodigoTexto_(vals[j][0]), name: String(vals[j][1] || '').trim() };
      }
    }
  }
  if (keyNom) {
    for (let k = 0; k < vals.length; k++) {
      if (String(vals[k][1] || '').trim().toLowerCase() === keyNom) {
        return { row: k + 2, id: String(vals[k][11] || '').trim(), barcode: normalizarCodigoTexto_(vals[k][0]), name: String(vals[k][1] || '').trim() };
      }
    }
  }
  return null;
}

function obtenerFilasLotesProducto_(shL, prodId, tz) {
  const res = [];
  const last = shL.getLastRow();
  if (last < 2 || !prodId) return res;
  const vals = shL.getRange(2, 1, last - 1, HEADERS_LOTES.length).getValues();
  for (let i = 0; i < vals.length; i++) {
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
  const last = shL.getLastRow();
  if (last < 2 || !prodId) return 0;
  const vals = shL.getRange(2, 3, last - 1, 4).getValues();
  let total = 0;
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][3] || '').trim() === prodId) {
      total += aNumero_(vals[i][0]);
    }
  }
  return redondear3_(total);
}

function registrarMovimientos_(shM, logs) {
  if (!logs || !logs.length) return;
  if (shM.getMaxRows() < 2) shM.insertRowAfter(1);
  shM.insertRowsBefore(2, logs.length);
  shM.getRange(2, 2, logs.length, 1).setNumberFormat('@');
  shM.getRange(2, 4, logs.length, 2).setNumberFormat('0.###');
  shM.getRange(2, 1, logs.length, HEADERS_MOVIMIENTOS.length).setValues(logs.slice().reverse());

  const last = shM.getLastRow();
  if (last > MAX_MOVIMIENTOS + 1) {
    shM.deleteRows(MAX_MOVIMIENTOS + 2, last - (MAX_MOVIMIENTOS + 1));
  }
}

function actualizarFiltro_(sheet, numCols) {
  try {
    const flt = sheet.getFilter();
    if (flt) flt.remove();
    const last = Math.max(2, sheet.getLastRow());
    sheet.getRange(1, 1, last, numCols).createFilter();
  } catch (err) {}
}

function formulaStockLotes_(rowNum) {
  return '=SUMIF(' + HOJA_LOTES + '!$F$2:$F, L' + rowNum + ', ' + HOJA_LOTES + '!$C$2:$C)';
}

function compararLotesFecha_(a, b) {
  const ea = a && a.expiryDate ? String(a.expiryDate) : '';
  const eb = b && b.expiryDate ? String(b.expiryDate) : '';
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
  const s = normalizarCodigoTexto_(c).replace(/[\s\u0000-\u001f\u007f-\u009f\u200b-\u200d\ufeff]/g, '').toUpperCase();
  return /^\d+$/.test(s) ? s.replace(/^0+/, '') : s;
}

function esSi_(v) {
  if (v === true) return true;
  const s = String(v || '').trim().toLowerCase();
  return s === 'sí' || s === 'si' || s === 'true' || s === '1' || s === 'x' || s === 'yes';
}

function aNumero_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  let s = String(v || '').trim();
  if (!s) return 0;
  s = s.replace(/\$/g, '').replace(/\s+/g, '');
  if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (s.indexOf(',') >= 0) {
    s = s.replace(',', '.');
  }
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function normalizarFecha_(v, tz) {
  if (v === null || v === undefined || v === '') return null;
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, tz || 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
  }
  const s = String(v).trim();
  if (!s) return null;
  const mIso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (mIso) {
    return mIso[1] + '-' + pad2_(mIso[2]) + '-' + pad2_(mIso[3]);
  }
  const mLat = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (mLat) {
    const anio = mLat[3].length === 2 ? ('20' + mLat[3]) : mLat[3];
    return anio + '-' + pad2_(mLat[2]) + '-' + pad2_(mLat[1]);
  }
  return null;
}

function pad2_(n) {
  const s = String(parseInt(n, 10) || 0);
  return s.length < 2 ? '0' + s : s;
}

function redondear2_(n) { return Math.round((Number(n) || 0) * 100) / 100; }
function redondear3_(n) { return Math.round((Number(n) || 0) * 1000) / 1000; }


/*************************************************************
 *  LECTOR DE FACTURAS CON FOTO
 *  Recibe la foto desde la app, se la manda a Gemini y
 *  devuelve los renglones para revisar antes de cargarlos.
 *************************************************************/

function leerFacturaConGemini(data) {
  try {
    const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
    if (!apiKey) {
      return jsonOut({ ok: false, error: 'falta cargar GEMINI_KEY en las propiedades del script' });
    }
    if (!data.imageBase64) {
      return jsonOut({ ok: false, error: 'no llegó la foto' });
    }

    const instruccion =
      'Sos un asistente de una despensa en Argentina. En la imagen hay una factura o remito de un proveedor. ' +
      'Devolvé SOLO un objeto JSON, sin explicaciones y sin markdown, con esta forma exacta: ' +
      '{"proveedor":"","tipoComprobante":"","items":[{"nombre":"","bultos":0,"unidadesPorBulto":0,"precioUnitario":0,"descuento":0,"importe":0,"precioSugerido":0}],' +
      '"subtotal":0,"iva":0,"noGravado":0,"percepciones":0,"total":0} . ' +
      'Todos los números con punto decimal, sin signo de peso y sin separador de miles. ' +
      'Para cada renglón: ' +
      '"bultos" es la cantidad de la columna de cantidad, bultos o unidades vendidas (columna BUL. o CANT.). ' +
      '"unidadesPorBulto" sale de la descripción: si dice X12, X24, X6, PACK 6, CJ 12 o similar, poné ese número; ' +
      'si el producto se vende suelto o no se aclara, poné 1. ' +
      '"precioUnitario" es el precio de la columna PR.UNIT o PRECIO UNITARIO tal cual está impreso, sin agregarle impuestos. ' +
      '"descuento" es el porcentaje de la columna DESC. o DTO. (0 si no hay). ' +
      '"importe" es el número de la columna IMPORTE o TOTAL de ese renglón tal cual está impreso. ' +
      'No inventes: si un número no se lee, poné 0. ' +
      'Los renglones de totales, subtotales, IVA, percepciones o descuentos generales NO van en "items": ' +
      'esos valores van en los campos "subtotal", "iva", "noGravado", "percepciones" y "total" del pie de la factura ' +
      '(si alguno no figura, poné 0). ' +
      'Si la factura trae una columna de precio sugerido de venta al público (PRECIO SUG., SUGERIDO, P.V.P. o similar), ' +
      'poné ese valor en "precioSugerido"; si no la trae, poné 0. ' +
      'En "proveedor" poné el nombre de la empresa que emite la factura. ' +
      'En "tipoComprobante" poné la letra del comprobante tal como figura en el recuadro del encabezado: ' +
      '"A", "B", "C", "M" o "X". Si es un remito o presupuesto sin letra, poné "REMITO" o "PRESUPUESTO". ' +
      'Si no se distingue, dejalo vacío. ' +
      'Importante con los totales: "subtotal" es el neto gravado sin IVA; "iva" es la suma de TODAS las ' +
      'columnas de IVA (21%, 10.5%, etc.); "percepciones" es la suma de percepciones de IVA, ingresos brutos, ' +
      'ABASTO o similares; "noGravado" es lo no gravado o exento; "total" es el importe final a pagar. ' +
      'Copiá esos números tal cual están impresos, no los calcules vos.';

    const cuerpo = {
      contents: [{
        parts: [
          { text: instruccion },
          { inline_data: { mime_type: 'image/jpeg', data: data.imageBase64 } }
        ]
      }],
      generationConfig: {
        temperature: 0,
        response_mime_type: 'application/json',
        maxOutputTokens: 4096,
        // los modelos nuevos "piensan" antes de responder y eso tarda muchísimo;
        // para copiar números de una factura no hace falta
        thinkingConfig: { thinkingBudget: 0 }
      }
    };

    // Orden de preferencia: primero los rápidos de siempre. La lista que devuelve
    // Google se usa solo para sumar alternativas si ninguno de estos anda.
    const modelos = ordenarModelos_(modelosDisponibles_(apiKey));
    let texto = null, ultimoError = '', modeloUsado = '', arranque = new Date().getTime();

    for (let i = 0; i < modelos.length; i++) {
      const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + modelos[i] + ':generateContent';
      // Primer tiro con thinkingBudget 0 (más rápido). Si el modelo no lo acepta,
      // repetimos sin esa opción en vez de darlo por perdido.
      for (let intento = 0; intento < 2; intento++) {
        const payload = JSON.parse(JSON.stringify(cuerpo));
        if (intento === 1) delete payload.generationConfig.thinkingConfig;
        const resp = UrlFetchApp.fetch(url, {
          method: 'post',
          contentType: 'application/json',
          headers: { 'x-goog-api-key': apiKey },
          payload: JSON.stringify(payload),
          muteHttpExceptions: true
        });
        const code = resp.getResponseCode();
        const respuesta = resp.getContentText();
        if (code === 200) {
          modeloUsado = modelos[i];
          const out = JSON.parse(respuesta);
          texto = out &&
                  out.candidates &&
                  out.candidates[0] &&
                  out.candidates[0].content &&
                  out.candidates[0].content.parts &&
                  out.candidates[0].content.parts[0] &&
                  out.candidates[0].content.parts[0].text;
          if (texto) break;
        }
        ultimoError = 'HTTP ' + code + ' ' + respuesta.substring(0, 180);
        if (code !== 400) break; // 400 = opción no soportada, vale reintentar sin ella
      }
      if (texto) break;
    }

    if (!texto) {
      return jsonOut({ ok: false, error: (ultimoError || 'el modelo no devolvió texto') + ' | modelos probados: ' + modelos.join(', ') });
    }

    // Por si viene envuelto en ```json ... ```
    texto = texto.replace(/```json/gi, '').replace(/```/g, '').trim();
    const datos = JSON.parse(texto);
    const items = (datos.items || []).map(function (it) {
      return {
        nombre: String(it.nombre || '').trim(),
        bultos: Number(it.bultos) || 0,
        unidadesPorBulto: Number(it.unidadesPorBulto) || 1,
        precioUnitario: Number(it.precioUnitario) || 0,
        descuento: Number(it.descuento) || 0,
        importe: Number(it.importe) || 0,
        precioSugerido: Number(it.precioSugerido) || 0
      };
    }).filter(function (it) { return it.nombre; });

    return jsonOut({
      ok: true,
      proveedor: String(datos.proveedor || '').trim(),
      tipoComprobante: String(datos.tipoComprobante || '').trim().toUpperCase(),
      modelo: modeloUsado,
      segundos: Math.round((new Date().getTime() - arranque) / 100) / 10,
      items: items,
      subtotal: Number(datos.subtotal) || 0,
      iva: Number(datos.iva) || 0,
      noGravado: Number(datos.noGravado) || 0,
      percepciones: Number(datos.percepciones) || 0,
      total: Number(datos.total) || 0
    });

  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}


/**
 * Pregunta a Google qué modelos puede usar esta clave y devuelve
 * los que sirven para leer imágenes, del más nuevo al más viejo.
 */
function modelosDisponibles_(apiKey) {
  try {
    const cache = CacheService.getScriptCache();
    const guardado = cache.get('modelos_gemini');
    if (guardado) return JSON.parse(guardado);
    const resp = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', {
      method: 'get',
      headers: { 'x-goog-api-key': apiKey },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) return [];
    const lista = (JSON.parse(resp.getContentText()).models || [])
      .filter(function (m) {
        const met = m.supportedGenerationMethods || [];
        return met.indexOf('generateContent') !== -1;
      })
      .map(function (m) { return String(m.name || '').replace('models/', ''); })
      .filter(function (n) {
        // solo modelos de texto/imagen, sin los de audio, embeddings ni generación de imágenes
        return n.indexOf('gemini') === 0 &&
               n.indexOf('embedding') === -1 &&
               n.indexOf('image') === -1 &&
               n.indexOf('tts') === -1 &&
               n.indexOf('live') === -1 &&
               n.indexOf('vision') === -1;
      });
    // Primero los "flash" (rápidos y baratos), después el resto
    const flash = lista.filter(function (n) { return n.indexOf('flash') !== -1; });
    const resto = lista.filter(function (n) { return n.indexOf('flash') === -1; });
    const elegidos = flash.concat(resto).slice(0, 6);
    cache.put('modelos_gemini', JSON.stringify(elegidos), 21600); // 6 horas
    return elegidos;
  } catch (e) {
    return [];
  }
}

/**
 * Ejecutá esta función desde el editor para ver qué modelos tenés habilitados.
 * El resultado aparece en el registro de ejecución (Ver → Registros).
 */
function verModelos() {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!apiKey) { Logger.log('Falta cargar GEMINI_KEY en Propiedades del script'); return; }
  const resp = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', {
    method: 'get',
    headers: { 'x-goog-api-key': apiKey },
    muteHttpExceptions: true
  });
  Logger.log('Código: ' + resp.getResponseCode());
  Logger.log(resp.getContentText().substring(0, 3000));
  Logger.log('Elegidos: ' + modelosDisponibles_(apiKey).join(', '));
}


/**
 * Pone adelante los modelos rápidos y conocidos, y deja el resto como respaldo.
 * Así no nos toca de casualidad uno lento que tarde minutos en contestar.
 */
function ordenarModelos_(disponibles) {
  // Primero los más precisos: leer mal un número cuesta plata.
  // Los "lite" quedan de respaldo por si los otros fallan.
  const preferidos = [
    'gemini-flash-latest',
    'gemini-2.5-flash',
    'gemini-2.0-flash',
    'gemini-flash-lite-latest',
    'gemini-2.5-flash-lite'
  ];
  const lista = disponibles && disponibles.length ? disponibles : [];
  const orden = [];
  // 1) los preferidos que estén disponibles (o todos, si no pudimos consultar la lista)
  preferidos.forEach(function (m) {
    if (!lista.length || lista.indexOf(m) !== -1) orden.push(m);
  });
  // 2) el resto de los disponibles, sin repetir ni meter los "preview" o "thinking"
  lista.forEach(function (m) {
    if (orden.indexOf(m) !== -1) return;
    if (m.indexOf('thinking') !== -1 || m.indexOf('preview') !== -1 || m.indexOf('exp') !== -1) return;
    orden.push(m);
  });
  if (!orden.length) orden.push('gemini-flash-latest', 'gemini-2.0-flash');
  return orden.slice(0, 6);
}

/**
 * Ejecutá esta función desde el editor para ver en qué orden va a probar los modelos.
 */
function verOrdenModelos() {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!apiKey) { Logger.log('Falta cargar GEMINI_KEY'); return; }
  CacheService.getScriptCache().remove('modelos_gemini');
  Logger.log('Disponibles: ' + modelosDisponibles_(apiKey).join(', '));
  Logger.log('Orden que va a usar: ' + ordenarModelos_(modelosDisponibles_(apiKey)).join(', '));
}


/*************************************************************
 *  AVISOS DE INGRESOS DE MERCADO PAGO (ANTI-ESTAFAS)
 *
 *  Combina hasta 3 fuentes verificadas en un solo feed:
 *   1) API oficial de Mercado Pago (Propiedad: MP_ACCESS_TOKEN)
 *      -> QR de MP, Point/tarjeta y pagos entre cuentas MP.
 *   2) Notificación instantánea desde tu celular Android (MacroDroid)
 *      -> Transferencias por Alias/CVU desde CUALQUIER banco o
 *         billetera, QR y Point en 1–2 segundos.
 *   3) Mails oficiales de Mercado Pago en Gmail (Propiedad: MP_LEER_GMAIL = 1)
 *      -> Respaldo automático de transferencias recibidas sin celular.
 *************************************************************/

function obtenerPagosMP_() {
  const props = PropertiesService.getScriptProperties();
  const mpToken = String(props.getProperty('MP_ACCESS_TOKEN') || '').trim();
  const leerGmail = String(props.getProperty('MP_LEER_GMAIL') || '').trim() === '1';

  let lista = [];
  let apiError = '';

  // 1) API oficial de Mercado Pago (QR, Point/tarjeta y pagos MP)
  if (mpToken) {
    try {
      const apiPagos = consultarApiMercadoPago_(mpToken);
      lista = lista.concat(apiPagos);
    } catch (err) {
      apiError = String(err && err.message ? err.message : err);
    }
  }

  // 2) Mails oficiales de Mercado Pago en Gmail (opcional, respaldo de transferencias CVU)
  if (leerGmail) {
    try {
      escanearMailsMP_();
    } catch (err) {
      // Si falta autorizar Gmail, no frenamos el resto de las fuentes
    }
  }

  // 3) Ingresos guardados desde celular (MacroDroid), Gmail o pruebas
  const hojaPagos = leerIngresosMPDeHoja_(40);
  lista = lista.concat(hojaPagos);

  // Unificar y quitar duplicados (ej: mismo cobro visto por API y por celular)
  const unificados = deduplicarPagosMP_(lista).slice(0, 35);

  let ultimaNotif = null;
  try {
    const rawNotif = props.getProperty('MP_ULTIMA_NOTIF_RAW');
    if (rawNotif) ultimaNotif = JSON.parse(rawNotif);
  } catch (e) {}

  return {
    ok: true,
    config: {
      apiActiva: Boolean(mpToken),
      gmailActivo: leerGmail,
      apiError: apiError,
      ultimaNotif: ultimaNotif
    },
    pagos: unificados,
    ahora: new Date().toISOString()
  };
}

function consultarApiMercadoPago_(token) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('mp_api_pagos_v1');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  const myUserId = obtenerUserIdMP_(token);
  const url = 'https://api.mercadopago.com/v1/payments/search?sort=date_created&criteria=desc&limit=25&status=approved';
  const resp = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { 'Authorization': 'Bearer ' + token },
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  if (code !== 200) {
    throw new Error('Mercado Pago API HTTP ' + code);
  }

  const data = JSON.parse(resp.getContentText() || '{}');
  const results = Array.isArray(data.results) ? data.results : [];
  const pagos = [];

  for (let i = 0; i < results.length; i++) {
    const p = results[i];
    if (!p || p.status !== 'approved') continue;
    const monto = Number(p.transaction_amount) || 0;
    if (monto <= 0) continue;

    // Filtrar SOLO cobros recibidos (donde mi cuenta es collector_id), nunca compras mías
    if (myUserId && p.collector_id && String(p.collector_id) !== String(myUserId)) continue;
    if (p.operation_type === 'money_exchange' || p.operation_type === 'investment') continue;

    const pagador = extraerPagadorDesdeApiMP_(p);
    const medio = mapearMedioMP_(p);
    const fecha = p.date_approved || p.date_created || new Date().toISOString();

    pagos.push({
      id: 'mp_' + String(p.id),
      fecha: fecha,
      monto: redondear2_(monto),
      pagador: pagador,
      medio: medio,
      origen: 'API Mercado Pago',
      detalle: String(p.description || p.payment_method_id || '').trim()
    });
  }

  cache.put('mp_api_pagos_v1', JSON.stringify(pagos), 4);
  return pagos;
}

function obtenerUserIdMP_(token) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('mp_user_id_v1');
  if (cached) return cached;
  try {
    const resp = UrlFetchApp.fetch('https://api.mercadopago.com/users/me', {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() === 200) {
      const me = JSON.parse(resp.getContentText() || '{}');
      if (me && me.id) {
        const idStr = String(me.id);
        cache.put('mp_user_id_v1', idStr, 21600);
        return idStr;
      }
    }
  } catch (e) {}
  return '';
}

function extraerPagadorDesdeApiMP_(p) {
  const payer = p.payer || {};
  const full = [payer.first_name, payer.last_name].filter(Boolean).join(' ').trim();
  if (full) return full;
  if (p.card && p.card.cardholder && p.card.cardholder.name) {
    return String(p.card.cardholder.name).trim();
  }
  if (payer.email && payer.email.indexOf('@') !== -1) {
    return String(payer.email).split('@')[0];
  }
  if (p.description) return String(p.description).trim();
  return 'Cliente Mercado Pago';
}

function mapearMedioMP_(p) {
  const op = String(p.operation_type || '').toLowerCase();
  const pt = String(p.payment_type_id || '').toLowerCase();
  const pm = String(p.payment_method_id || '').toLowerCase();

  if (op === 'money_transfer' || pt === 'bank_transfer' || pm === 'cvu' || pm === 'debin_transfer') {
    return 'Transferencia';
  }
  if (pt === 'debit_card') return op === 'pos_payment' ? 'Débito (Point)' : 'Tarjeta débito';
  if (pt === 'credit_card') return op === 'pos_payment' ? 'Crédito (Point)' : 'Tarjeta crédito';
  if (pt === 'prepaid_card') return 'Tarjeta prepaga';
  if (op === 'pos_payment') return 'QR / Point MP';
  if (pt === 'account_money') return 'QR / Dinero en cuenta';
  return 'Mercado Pago';
}

function registrarNotificacionMP_(data) {
  const titulo = String(data.titulo || '').trim();
  const texto = String(data.texto || '').trim();
  const app = String(data.app || 'Mercado Pago').trim();
  const montoManual = aNumero_(data.monto);
  const pagadorManual = String(data.pagador || '').trim();

  let parsed = null;
  if (montoManual > 0) {
    parsed = {
      esIngreso: true,
      monto: redondear2_(montoManual),
      pagador: pagadorManual || extraerPagadorMP_(titulo + ' ' + texto) || 'Transferencia recibida',
      medio: detectarMedioTextoMP_(titulo + ' ' + texto, app),
      detalle: (titulo + (texto ? ' · ' + texto : '')).slice(0, 180)
    };
  } else {
    parsed = parsearNotificacionMP_(titulo, texto, app);
  }

  if (!parsed || !parsed.esIngreso || !(parsed.monto > 0)) {
    guardarUltimaNotifMP_({
      fecha: new Date().toISOString(),
      app: app,
      titulo: titulo.slice(0, 90),
      texto: texto.slice(0, 140),
      aceptada: false,
      motivo: 'Ignorada (sin monto o frase de ingreso)'
    });
    return {
      ok: true,
      ignorado: true,
      motivo: 'La notificación no corresponde a un ingreso de dinero'
    };
  }

  // Evitar duplicados si MacroDroid dispara 2 veces la misma notificación en pocos segundos
  const recientes = leerIngresosMPDeHoja_(10);
  const ahoraMs = new Date().getTime();
  for (let i = 0; i < recientes.length; i++) {
    const r = recientes[i];
    const diffMs = Math.abs(ahoraMs - new Date(r.fecha).getTime());
    if (diffMs < 45000 && Math.abs(r.monto - parsed.monto) < 0.01 && r.detalle === parsed.detalle) {
      return { ok: true, duplicado: true, ingreso: r };
    }
  }

  const ingreso = {
    id: 'cel_' + ahoraMs + '_' + Math.floor(Math.random() * 1000),
    fecha: new Date().toISOString(),
    monto: parsed.monto,
    pagador: parsed.pagador,
    medio: parsed.medio,
    origen: 'Celular (' + app + ')',
    detalle: parsed.detalle
  };

  guardarIngresoMPEnHoja_(ingreso);
  guardarUltimaNotifMP_({
    fecha: ingreso.fecha,
    app: app,
    titulo: titulo.slice(0, 90),
    texto: texto.slice(0, 140),
    aceptada: true,
    monto: ingreso.monto,
    motivo: 'Registrada (' + ingreso.medio + ')'
  });
  return { ok: true, ingreso: ingreso };
}

function guardarUltimaNotifMP_(info) {
  try {
    PropertiesService.getScriptProperties().setProperty('MP_ULTIMA_NOTIF_RAW', JSON.stringify(info));
  } catch (e) {}
}

function escanearMailsMP_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('mp_gmail_throttle_v1')) return;
  cache.put('mp_gmail_throttle_v1', '1', 15);

  const threads = GmailApp.search('(from:mercadopago.com OR from:naranjax.com OR from:naranja.com) newer_than:1d', 0, 12);
  if (!threads || !threads.length) return;

  const existentes = leerIngresosMPDeHoja_(60);
  const idsExistentes = {};
  for (let i = 0; i < existentes.length; i++) {
    idsExistentes[existentes[i].id] = true;
  }

  for (let t = 0; t < threads.length; t++) {
    const msgs = threads[t].getMessages();
    for (let m = 0; m < msgs.length; m++) {
      const msg = msgs[m];
      const mailId = 'mail_' + msg.getId();
      if (idsExistentes[mailId]) continue;

      const remitente = String(msg.getFrom() || '').toLowerCase();
      const esNaranja = remitente.indexOf('naranja') !== -1;
      const appMail = esNaranja ? 'Naranja X' : 'Mercado Pago';
      const asunto = String(msg.getSubject() || '');
      const cuerpo = String(msg.getPlainBody() || '').slice(0, 1500);
      const parsed = parsearNotificacionMP_(asunto, cuerpo, appMail);
      if (!parsed || !parsed.esIngreso || !(parsed.monto > 0)) continue;

      const ingreso = {
        id: mailId,
        fecha: msg.getDate().toISOString(),
        monto: parsed.monto,
        pagador: parsed.pagador,
        medio: parsed.medio,
        origen: 'Mail ' + appMail,
        detalle: asunto.slice(0, 180)
      };
      guardarIngresoMPEnHoja_(ingreso);
      idsExistentes[mailId] = true;
    }
  }
}

function parsearNotificacionMP_(titulo, texto, app) {
  const combinado = (String(titulo || '') + ' ' + String(texto || '')).replace(/\s+/g, ' ').trim();
  if (!combinado) return { esIngreso: false };

  const low = combinado.toLowerCase();

  // Rechazar explícitamente egresos, rechazos, seguridad, rendimientos o promociones
  const bloqueados = [
    'transferiste', 'pagaste', 'enviaste', 'compraste', 'retiraste',
    'rechazad', 'cancelad', 'devolvi', 'reembols', 'código de seguridad',
    'codigo de seguridad', 'iniciaste sesión', 'iniciaste sesion',
    'vencimiento de', 'cuota', 'promoción', 'promocion', 'cashback',
    'rendimientos', 'generaste', 'te prestamos',
    'frasco', 'resumen', 'débito automático', 'debito automatico',
    'préstamo', 'prestamo', 'ganaste', 'intereses', 'plazo fijo'
  ];
  for (let i = 0; i < bloqueados.length; i++) {
    if (low.indexOf(bloqueados[i]) !== -1) {
      return { esIngreso: false };
    }
  }

  // Aceptar frases reales de ingreso de dinero (Mercado Pago, Naranja X, bancos y billeteras AR)
  const positivos = [
    'recibiste', 'te transfirieron', 'te transfirió', 'te transfirio',
    'te pagaron', 'te pagó', 'te pago', 'te enviaron', 'te envió', 'te envio',
    'te llegó', 'te llego', 'llegó una transferencia', 'llego una transferencia',
    'ingresó dinero', 'ingreso dinero', 'ingresaron', 'ingresó $', 'ingreso $',
    'acreditó', 'acredito', 'te acreditaron', 'se acreditaron', 'acreditación', 'acreditacion',
    'cobro aprobado', 'pago recibido', 'transferencia recibida', 'dinero recibido',
    'cobro recibido', 'te depositaron', 'depósito recibido', 'deposito recibido',
    'nuevo pago', 'cobraste', 'ingreso de dinero', 'ya tenés $', 'ya tenes $'
  ];
  let coincideIngreso = false;
  for (let j = 0; j < positivos.length; j++) {
    if (low.indexOf(positivos[j]) !== -1) {
      coincideIngreso = true;
      break;
    }
  }
  if (!coincideIngreso) return { esIngreso: false };

  const monto = extraerMontoARS_(combinado);
  if (!(monto > 0)) return { esIngreso: false };

  return {
    esIngreso: true,
    monto: redondear2_(monto),
    pagador: extraerPagadorMP_(combinado) || 'Transferencia recibida',
    medio: detectarMedioTextoMP_(combinado, app),
    detalle: combinado.slice(0, 180)
  };
}

function extraerMontoARS_(texto) {
  const s = String(texto || '');
  // Busca formatos argentinos: "$ 5.450,50", "$5450", "ARS 12.000,00", "$ 1.250"
  const m = s.match(/(?:\$|ARS)\s*([0-9]{1,3}(?:\.[0-9]{3})+(?:,[0-9]{1,2})?|[0-9]+(?:,[0-9]{1,2})?|[0-9]+(?:\.[0-9]{1,2})?)/i);
  if (!m) return 0;
  let numStr = m[1];
  if (numStr.indexOf('.') >= 0 && numStr.indexOf(',') >= 0) {
    numStr = numStr.replace(/\./g, '').replace(',', '.');
  } else if (numStr.indexOf(',') >= 0) {
    numStr = numStr.replace(',', '.');
  } else if (/^\d{1,3}(\.\d{3})+$/.test(numStr)) {
    // Ej: 5.450 o 12.000 (punto como separador de miles argentino)
    numStr = numStr.replace(/\./g, '');
  }
  const n = parseFloat(numStr);
  return isNaN(n) ? 0 : n;
}

function extraerPagadorMP_(texto) {
  const s = String(texto || '').replace(/\s+/g, ' ').trim();
  // 1) Ej Naranja X: "Recibiste $ 1.400 😊 Gomez Fernandez Leandr te envió dinero."
  const sinApp = s.replace(/^(?:mercado\s+pago|naranja\s*x?)\s*[:·\-–]?\s*/i, '');
  let m = sinApp.match(/([A-ZÁÉÍÓÚÑa-záéíóúñ][A-ZÁÉÍÓÚÑa-záéíóúñ\s]{1,42}?)\s+te\s+(?:transfirió|transfirio|pagó|pago|envió|envio)/i);
  if (m && m[1]) {
    const cand = m[1].replace(/^recibiste\s*/i, '').trim();
    if (cand && !/^(dinero|pago|transferencia|mercado\s+pago|naranja\s*x?)$/i.test(cand)) {
      return cand;
    }
  }
  // 2) Ej Mercado Pago: "Recibiste $ 3.100 De Lucia Crespo desde Mercado Pago"
  m = s.match(/\bde\s+([A-ZÁÉÍÓÚÑa-záéíóúñ][A-ZÁÉÍÓÚÑa-záéíóúñ\s\.]{1,42}?)(?:\s+(?:desde|con|por|en|el|a\s+tu|vía|via|\$|ARS)\b|[\.,!¡]|$)/i);
  if (m && m[1]) {
    const cand = m[1].trim();
    if (!/^(dinero|pago|transferencia|mercado\s+pago|naranja\s*x?|tu\s+cuenta(?:\s+naranja\s*x?)?)$/i.test(cand)) {
      return cand;
    }
  }
  return '';
}

function detectarMedioTextoMP_(texto, app) {
  const low = String(texto || '').toLowerCase();
  const appStr = String(app || '').trim();
  const appLow = appStr.toLowerCase();
  const sufijoApp = (appLow && appLow.indexOf('mercado') === -1 && appLow.indexOf('gmail') === -1)
    ? (' · ' + appStr)
    : '';
  if (low.indexOf('qr') !== -1) return 'QR' + sufijoApp;
  if (low.indexOf('point') !== -1) return 'Point / Tarjeta';
  if (low.indexOf('débito') !== -1 || low.indexOf('debito') !== -1) return 'Tarjeta débito' + sufijoApp;
  if (low.indexOf('crédito') !== -1 || low.indexOf('credito') !== -1) return 'Tarjeta crédito' + sufijoApp;
  if (low.indexOf('tarjeta') !== -1) return 'Tarjeta' + sufijoApp;
  if (low.indexOf('transfer') !== -1 || low.indexOf('transfir') !== -1 || low.indexOf('te envió') !== -1 || low.indexOf('te envio') !== -1 || low.indexOf('cvu') !== -1 || low.indexOf('alias') !== -1) {
    return 'Transferencia' + sufijoApp;
  }
  return appStr && appLow.indexOf('gmail') === -1 ? appStr : 'Mercado Pago';
}

function asegurarHojaIngresosMP_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA_INGRESOS_MP);
  if (!sh) sh = ss.insertSheet(HOJA_INGRESOS_MP);
  asegurarEncabezado_(sh, HEADERS_INGRESOS_MP, '#065F46');
  return sh;
}

function guardarIngresoMPEnHoja_(ingreso) {
  const sh = asegurarHojaIngresosMP_();
  if (sh.getMaxRows() < 2) sh.insertRowAfter(1);
  sh.insertRowBefore(2);
  sh.getRange(2, 1, 1, 2).setNumberFormat('@');
  sh.getRange(2, 3).setNumberFormat('#,##0.00');
  sh.getRange(2, 1, 1, HEADERS_INGRESOS_MP.length).setValues([[
    String(ingreso.id || ''),
    String(ingreso.fecha || new Date().toISOString()),
    redondear2_(ingreso.monto || 0),
    String(ingreso.pagador || ''),
    String(ingreso.medio || ''),
    String(ingreso.origen || ''),
    String(ingreso.detalle || '')
  ]]);

  const last = sh.getLastRow();
  if (last > MAX_INGRESOS_MP + 1) {
    sh.deleteRows(MAX_INGRESOS_MP + 2, last - (MAX_INGRESOS_MP + 1));
  }
}

function leerIngresosMPDeHoja_(limit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(HOJA_INGRESOS_MP);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];
  const cant = Math.min(limit || 40, last - 1);
  const vals = sh.getRange(2, 1, cant, HEADERS_INGRESOS_MP.length).getValues();
  const out = [];
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const monto = aNumero_(r[2]);
    if (!(monto > 0)) continue;
    const fechaVal = (Object.prototype.toString.call(r[1]) === '[object Date]')
      ? r[1].toISOString()
      : String(r[1] || '');
    out.push({
      id: String(r[0] || ('hoja_' + i)),
      fecha: fechaVal,
      monto: redondear2_(monto),
      pagador: String(r[3] || ''),
      medio: String(r[4] || ''),
      origen: String(r[5] || ''),
      detalle: String(r[6] || '')
    });
  }
  return out;
}

function deduplicarPagosMP_(lista) {
  const ordenados = (lista || []).slice().sort(function (a, b) {
    return new Date(b.fecha).getTime() - new Date(a.fecha).getTime();
  });
  const unicos = [];
  const idsVistos = {};

  for (let i = 0; i < ordenados.length; i++) {
    const item = ordenados[i];
    if (!item || !(item.monto > 0)) continue;
    if (idsVistos[item.id]) continue;

    // Si otra fuente (ej: API + Celular) registró exactamente el mismo monto en un rango de 2 minutos
    const tItem = new Date(item.fecha).getTime();
    let dup = null;
    for (let j = 0; j < unicos.length; j++) {
      const u = unicos[j];
      const dt = Math.abs(tItem - new Date(u.fecha).getTime());
      if (dt < 120000 && Math.abs(u.monto - item.monto) < 0.01 && u.origen !== item.origen) {
        dup = u;
        break;
      }
    }
    if (dup) {
      if (dup.origen.indexOf(item.origen) === -1) {
        dup.origen = dup.origen + ' + ' + item.origen;
      }
      if ((!dup.pagador || dup.pagador === 'Cliente Mercado Pago' || dup.pagador === 'Transferencia recibida') && item.pagador) {
        dup.pagador = item.pagador;
      }
      idsVistos[item.id] = true;
      continue;
    }

    idsVistos[item.id] = true;
    unicos.push(item);
  }
  return unicos;
}

/**
 * Ejecutá esta función UNA SOLA VEZ desde el editor de Apps Script
 * solo si activaste MP_LEER_GMAIL = 1, para autorizar el permiso de lectura de Gmail.
 */
function autorizarGmailMP() {
  const threads = GmailApp.search('from:mercadopago.com newer_than:7d', 0, 5);
  Logger.log('Gmail autorizado correctamente. Mails de Mercado Pago encontrados (últimos 7 días): ' + threads.length);
}

/**
 * Ejecutá esta función desde el editor para probar tu MP_ACCESS_TOKEN.
 */
function probarApiMP() {
  const token = PropertiesService.getScriptProperties().getProperty('MP_ACCESS_TOKEN');
  if (!token) { Logger.log('Falta cargar MP_ACCESS_TOKEN en Propiedades del script'); return; }
  CacheService.getScriptCache().remove('mp_api_pagos_v1');
  const pagos = consultarApiMercadoPago_(token);
  Logger.log('Conexión OK. Últimos pagos aprobados encontrados: ' + pagos.length);
  if (pagos.length) Logger.log(JSON.stringify(pagos[0]));
}
