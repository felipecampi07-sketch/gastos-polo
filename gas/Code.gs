// ============================================================
// GASTOS POLO — Apps Script Backend
// Propiedades requeridas (Script Properties):
//   SHEET_ID  → ID del Google Sheet
//   API_KEY   → clave secreta que usa la PWA
//   MP_ACCESS_TOKEN → (Fase 6) token de Mercado Pago
// ============================================================

function doGet(e) {
  return handleRequest(e);
}

// Apps Script no soporta CORS en doPost, así que todo va por GET
function handleRequest(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    const API_KEY = props.getProperty('API_KEY');
    const SHEET_ID = props.getProperty('SHEET_ID');

    const p = e.parameter || {};

    if (!API_KEY || p.key !== API_KEY) {
      return jsonOut({ error: 'Unauthorized' });
    }

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const action = p.action;

    switch (action) {
      case 'init':               return initSheets(ss);
      case 'getMovimientos':     return getMovimientos(ss, p);
      case 'addMovimiento':      return addMovimiento(ss, p);
      case 'updateMovimiento':   return updateMovimiento(ss, p);
      case 'deleteMovimiento':   return deleteMovimiento(ss, p.id);
      case 'getCategorias':      return getAll(ss, 'categorias');
      case 'addCategoria':       return addRow(ss, 'categorias', [uid(), p.nombre, p.tipo || 'gasto', p.emoji || '📌', p.color || '#888888']);
      case 'updateCategoria':    return updateRow(ss, 'categorias', p);
      case 'deleteCategoria':    return deleteRow(ss, 'categorias', p.id);
      case 'getMediosPago':      return getAll(ss, 'medios_pago');
      case 'addMedioPago':       return addRow(ss, 'medios_pago', [uid(), p.nombre, p.emoji || '💳']);
      case 'updateMedioPago':    return updateRow(ss, 'medios_pago', p);
      case 'deleteMedioPago':    return deleteRow(ss, 'medios_pago', p.id);
      case 'getGastosFijos':     return getAll(ss, 'gastos_fijos');
      case 'addGastoFijo':       return addRow(ss, 'gastos_fijos', [uid(), p.nombre, parseFloat(p.monto) || 0, p.categoria || '', p.medio_pago || '', parseInt(p.dia_del_mes) || 1, 'TRUE', p.nota || '']);
      case 'updateGastoFijo':    return updateRow(ss, 'gastos_fijos', p);
      case 'deleteGastoFijo':    return deleteRow(ss, 'gastos_fijos', p.id);
      case 'getCuotas':          return getAll(ss, 'cuotas');
      case 'addCuota':           return addRow(ss, 'cuotas', [uid(), p.nombre, parseFloat(p.monto_cuota) || 0, parseInt(p.total_cuotas) || 1, 1, p.categoria || '', p.medio_pago || '', p.fecha_inicio || arDate(), p.nota || '']);
      case 'updateCuota':        return updateRow(ss, 'cuotas', p);
      case 'deleteCuota':        return deleteRow(ss, 'cuotas', p.id);
      case 'procesarRecurrentes': return procesarRecurrentes(ss);
      default:                   return jsonOut({ error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return jsonOut({ error: err.message });
  }
}

// ── Helpers ──────────────────────────────────────────────────

function jsonOut(data) {
  const out = ContentService.createTextOutput(JSON.stringify(data));
  out.setMimeType(ContentService.MimeType.JSON);
  return out;
}

function uid() {
  return Utilities.getUuid();
}

function arDate() {
  const now = new Date();
  const ar = new Date(now.getTime() - 3 * 60 * 60 * 1000);
  return ar.toISOString().substring(0, 10);
}

function arDateTime() {
  const now = new Date();
  const ar = new Date(now.getTime() - 3 * 60 * 60 * 1000);
  return ar.toISOString().replace('T', ' ').substring(0, 19);
}

function sheetToArray(sheet) {
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  const headers = rows[0];
  return rows.slice(1).filter(r => r[0] !== '').map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

function getAll(ss, sheetName) {
  return jsonOut(sheetToArray(ss.getSheetByName(sheetName)));
}

function addRow(ss, sheetName, values) {
  ss.getSheetByName(sheetName).appendRow(values);
  return jsonOut({ ok: true, id: values[0] });
}

function updateRow(ss, sheetName, data) {
  const sheet = ss.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(data.id)) {
      headers.forEach((h, j) => {
        if (h !== 'id' && data[h] !== undefined && data[h] !== '') {
          sheet.getRange(i + 1, j + 1).setValue(data[h]);
        }
      });
      return jsonOut({ ok: true });
    }
  }
  return jsonOut({ error: 'Not found' });
}

function deleteRow(ss, sheetName, id) {
  const sheet = ss.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return jsonOut({ ok: true });
    }
  }
  return jsonOut({ error: 'Not found' });
}

// ── MOVIMIENTOS ──────────────────────────────────────────────

function getMovimientos(ss, p) {
  let movs = sheetToArray(ss.getSheetByName('movimientos'));
  if (p.desde) movs = movs.filter(m => String(m.fecha) >= p.desde);
  if (p.hasta) movs = movs.filter(m => String(m.fecha) <= p.hasta);
  if (p.tipo)  movs = movs.filter(m => m.tipo === p.tipo);
  movs.sort((a, b) => String(b.fecha).localeCompare(String(a.fecha)));
  return jsonOut(movs);
}

function addMovimiento(ss, p) {
  const id = uid();
  const fecha = p.fecha || arDate();
  ss.getSheetByName('movimientos').appendRow([
    id, fecha, p.tipo || 'gasto', parseFloat(p.monto) || 0,
    p.categoria || '', p.medio_pago || '', p.nota || '',
    p.fuente || 'manual', p.fuente_id || '', arDateTime()
  ]);
  return jsonOut({ ok: true, id });
}

function updateMovimiento(ss, p) {
  return updateRow(ss, 'movimientos', p);
}

function deleteMovimiento(ss, id) {
  return deleteRow(ss, 'movimientos', id);
}

// ── RECURRENTES (gastos fijos + cuotas) ──────────────────────

function procesarRecurrentes(ss) {
  const today = arDate();
  const [year, month] = today.split('-');
  const monthPrefix = `${year}-${month}`;
  let count = 0;

  const movSheet = ss.getSheetByName('movimientos');
  const movRows = movSheet.getDataRange().getValues();

  function yaExiste(fuente, fuenteId) {
    return movRows.some((r, i) => i > 0 && r[7] === fuente && String(r[8]) === String(fuenteId) && String(r[1]).startsWith(monthPrefix));
  }

  // Gastos fijos
  const fijos = sheetToArray(ss.getSheetByName('gastos_fijos'));
  for (const gf of fijos) {
    if (String(gf.activo).toUpperCase() !== 'TRUE') continue;
    const dia = String(parseInt(gf.dia_del_mes)).padStart(2, '0');
    const fechaGasto = `${year}-${month}-${dia}`;
    if (today >= fechaGasto && !yaExiste('fijo', gf.id)) {
      movSheet.appendRow([uid(), fechaGasto, 'gasto', gf.monto, gf.categoria, gf.medio_pago, gf.nombre, 'fijo', gf.id, arDateTime()]);
      count++;
    }
  }

  // Cuotas
  const cuotas = sheetToArray(ss.getSheetByName('cuotas'));
  const cuotaSheet = ss.getSheetByName('cuotas');
  const cuotaRows = cuotaSheet.getDataRange().getValues();
  const cuotaHeaders = cuotaRows[0];

  for (let ci = 0; ci < cuotas.length; ci++) {
    const c = cuotas[ci];
    if (c.cuota_actual > c.total_cuotas) continue;

    const startParts = String(c.fecha_inicio).split('-');
    const startYear = parseInt(startParts[0]);
    const startMonth = parseInt(startParts[1]);
    const curYear = parseInt(year);
    const curMonth = parseInt(month);
    const monthsElapsed = (curYear - startYear) * 12 + (curMonth - startMonth);
    const expectedCuota = monthsElapsed + 1;

    if (expectedCuota !== parseInt(c.cuota_actual)) continue;
    if (yaExiste('cuota', c.id)) continue;

    const fechaCuota = `${year}-${month}-01`;
    const nota = `${c.nombre} (${c.cuota_actual}/${c.total_cuotas})`;
    movSheet.appendRow([uid(), fechaCuota, 'gasto', c.monto_cuota, c.categoria, c.medio_pago, nota, 'cuota', c.id, arDateTime()]);

    // Avanzar cuota_actual
    for (let ri = 1; ri < cuotaRows.length; ri++) {
      if (String(cuotaRows[ri][0]) === String(c.id)) {
        const colIdx = cuotaHeaders.indexOf('cuota_actual') + 1;
        cuotaSheet.getRange(ri + 1, colIdx).setValue(parseInt(c.cuota_actual) + 1);
        break;
      }
    }
    count++;
  }

  return jsonOut({ ok: true, procesados: count });
}

// ── INIT ─────────────────────────────────────────────────────

function initSheets(ss) {
  const schemas = {
    movimientos:  ['id','fecha','tipo','monto','categoria','medio_pago','nota','fuente','fuente_id','created_at'],
    categorias:   ['id','nombre','tipo','emoji','color'],
    medios_pago:  ['id','nombre','emoji'],
    gastos_fijos: ['id','nombre','monto','categoria','medio_pago','dia_del_mes','activo','nota'],
    cuotas:       ['id','nombre','monto_cuota','total_cuotas','cuota_actual','categoria','medio_pago','fecha_inicio','nota'],
  };

  for (const [name, headers] of Object.entries(schemas)) {
    if (!ss.getSheetByName(name)) {
      const sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
  }

  // Categorías seed
  const catSheet = ss.getSheetByName('categorias');
  if (catSheet.getLastRow() <= 1) {
    const seed = [
      [uid(),'Supermercado','gasto','🛒','#FF6B6B'],
      [uid(),'Comida','gasto','🍕','#FF8E53'],
      [uid(),'Transporte','gasto','🚗','#FFB347'],
      [uid(),'Salud','gasto','🏥','#4FC3F7'],
      [uid(),'Entretenimiento','gasto','🎮','#9C88FF'],
      [uid(),'Ropa','gasto','👕','#F8BBD9'],
      [uid(),'Hogar','gasto','🏠','#A5D6A7'],
      [uid(),'Servicios','gasto','⚡','#FFD54F'],
      [uid(),'Farmacia','gasto','💊','#80DEEA'],
      [uid(),'Educación','gasto','📚','#BCAAA4'],
      [uid(),'Trabajo','ingreso','💼','#4DFFA0'],
      [uid(),'Freelance','ingreso','🤝','#4DFFA0'],
      [uid(),'Regalo','ingreso','🎁','#4DFFA0'],
    ];
    catSheet.getRange(2, 1, seed.length, 5).setValues(seed);
  }

  // Medios de pago seed
  const mpSheet = ss.getSheetByName('medios_pago');
  if (mpSheet.getLastRow() <= 1) {
    const seed = [
      [uid(),'Efectivo','💵'],
      [uid(),'Débito','💳'],
      [uid(),'Crédito','💳'],
      [uid(),'Mercado Pago','📱'],
      [uid(),'Transferencia','🏦'],
    ];
    mpSheet.getRange(2, 1, seed.length, 3).setValues(seed);
  }

  return jsonOut({ ok: true });
}
