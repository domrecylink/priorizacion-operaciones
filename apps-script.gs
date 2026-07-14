/**
 * Priorizador de Solicitudes · Recylink
 * Puente entre el HTML y Google Sheets.
 *
 * PASOS DE INSTALACIÓN
 * 1. Abre tu planilla:
 *    https://docs.google.com/spreadsheets/d/13r0z3GtVo5vwMc_v2JcanLyo4y68dh3a33sYuZRephA
 * 2. Menú  Extensiones ▸ Apps Script.
 * 3. Borra el contenido y pega TODO este archivo. Guarda.
 * 4. Implementar ▸ Nueva implementación ▸ tipo "Aplicación web".
 *      - Ejecutar como: Yo
 *      - Quién tiene acceso: Cualquier persona con el vínculo
 *        (o "Cualquier usuario de tu dominio" si es interno)
 * 5. Copia la URL que termina en /exec.
 * 6. Pégala en el HTML, en la constante  API_URL.
 *
 * Las hojas "Solicitudes" y "Clientes" se crean solas con sus encabezados.
 * Cada fila = una solicitud, con su detalle y el puntaje de cada CSE en columnas.
 */

const SPREADSHEET_ID = '13r0z3GtVo5vwMc_v2JcanLyo4y68dh3a33sYuZRephA';
const SH_SOL = 'Solicitudes';
const SH_CLI = 'Clientes';
const CSES = ['Domingo', 'Lore', 'Lica', 'Rod'];
const GRADOS = [
  { label: 'Nice to have', factor: 0.10 },
  { label: 'Interesante',  factor: 0.25 },
  { label: 'Prioritario',  factor: 0.40 },
  { label: 'Necesario',    factor: 0.60 },
  { label: 'Crítico',      factor: 1.00 },
];

const SOL_HEADERS = [
  'id', 'nombre', 'area', 'solicita', 'estado', 'detalle', 'comentarioPO',
  'Domingo_valor', 'Domingo_ef', 'Lore_valor', 'Lore_ef',
  'Lica_valor', 'Lica_ef', 'Rod_valor', 'Rod_ef',
  'Valor_total', 'Ef_total', 'Total', 'Clientes_afectados', 'Metrica_cliente', 'clientes_json',
  'comentarios_json',
];
const CLI_HEADERS = ['id', 'nombre', 'cse', 'uf'];

function ss() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function sheet(name, headers) {
  var s = ss().getSheetByName(name) || ss().insertSheet(name);
  if (s.getLastRow() === 0) s.appendRow(headers);
  return s;
}

function doGet() {
  var data = readAll();
  data.rev = getRev();
  return json(data);
}

/**
 * Guardado con control de versión optimista:
 * el cliente envía baseRev (la revisión sobre la que hizo cambios).
 * Si otro usuario guardó antes, las revisiones no coinciden → se rechaza
 * y se devuelven los datos actuales para que el cliente recargue.
 * LockService serializa escrituras concurrentes.
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse(e.postData.contents);
    var rev = getRev();
    if (body.baseRev !== undefined && Number(body.baseRev) !== rev) {
      var data = readAll();
      data.rev = rev;
      return json({ ok: false, conflict: true, data: data });
    }
    writeAll(body.solicitudes || [], body.clientes || []);
    setRev(rev + 1);
    return json({ ok: true, rev: rev + 1 });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getRev() {
  return Number(PropertiesService.getScriptProperties().getProperty('rev')) || 0;
}
function setRev(v) {
  PropertiesService.getScriptProperties().setProperty('rev', String(v));
}

/**
 * RESPALDO DIARIO — ejecutar setupBackupTrigger() UNA VEZ desde el editor
 * (menú Ejecutar) para instalar el disparador. Copia Solicitudes y Clientes
 * a hojas ocultas Backup_<hoja>_<fecha> y borra respaldos de más de 14 días.
 */
function backupDaily() {
  var book = ss();
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  [SH_SOL, SH_CLI].forEach(function (name) {
    var src = book.getSheetByName(name);
    if (!src) return;
    var bkName = 'Backup_' + name + '_' + stamp;
    var old = book.getSheetByName(bkName);
    if (old) book.deleteSheet(old);
    src.copyTo(book).setName(bkName).hideSheet();
  });
  book.getSheets().forEach(function (sh) {
    var m = sh.getName().match(/^Backup_.*_(\d{4}-\d{2}-\d{2})$/);
    if (m && (new Date() - new Date(m[1])) > 14 * 24 * 3600 * 1000) book.deleteSheet(sh);
  });
}

function setupBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'backupDaily') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('backupDaily').timeBased().everyDays(1).atHour(3).create();
  backupDaily(); // primer respaldo inmediato
}

function readAll() {
  var clientes = rows(sheet(SH_CLI, CLI_HEADERS)).map(function (r) {
    return { id: Number(r.id), nombre: r.nombre, cse: r.cse, uf: Number(r.uf) || 0 };
  });
  var solicitudes = rows(sheet(SH_SOL, SOL_HEADERS)).map(function (r) {
    var scores = {};
    CSES.forEach(function (c) {
      scores[c] = { valor: cellScore(r[c + '_valor']), ef: cellScore(r[c + '_ef']) };
    });
    var cl = [];
    try { cl = JSON.parse(r.clientes_json || '[]'); } catch (_) {}
    var coms = [];
    try { coms = JSON.parse(r.comentarios_json || '[]'); } catch (_) {}
    return {
      id: Number(r.id), nombre: r.nombre, area: r.area, solicita: r.solicita,
      estado: r.estado || 'nueva',
      obs: r.detalle, po: r.comentarioPO, scores: scores, clientes: cl,
      comentarios: coms,
    };
  });
  return { solicitudes: solicitudes, clientes: clientes };
}

function rows(s) {
  var values = s.getDataRange().getValues();
  if (values.length < 2) return [];
  var head = values[0];
  return values.slice(1)
    .filter(function (r) { return r.join('') !== ''; })
    .map(function (r) {
      var o = {}; head.forEach(function (h, i) { o[h] = r[i]; }); return o;
    });
}

function writeAll(solicitudes, clientes) {
  var cliById = {};
  clientes.forEach(function (c) { cliById[c.id] = c; });

  var solRows = solicitudes.map(function (s) {
    var valor = 0, ef = 0;
    CSES.forEach(function (c) {
      valor += num(s.scores && s.scores[c] && s.scores[c].valor);
      ef += num(s.scores && s.scores[c] && s.scores[c].ef);
    });
    var metrica = 0;
    var legibles = (s.clientes || []).map(function (x) {
      var c = cliById[x.clienteId];
      var g = GRADOS[x.gradoIdx] || GRADOS[0];
      if (c) metrica += (Number(c.uf) || 0) * g.factor;
      return (c ? c.nombre : '?') + ' · ' + g.label + ' (' + g.factor.toFixed(2) + ')';
    }).join(' | ');
    return [
      s.id, s.nombre, s.area, s.solicita, s.estado || 'nueva', s.obs, s.po,
      scCell(s, 'Domingo', 'valor'), scCell(s, 'Domingo', 'ef'),
      scCell(s, 'Lore', 'valor'), scCell(s, 'Lore', 'ef'),
      scCell(s, 'Lica', 'valor'), scCell(s, 'Lica', 'ef'),
      scCell(s, 'Rod', 'valor'), scCell(s, 'Rod', 'ef'),
      valor, ef, valor + ef, legibles, Math.round(metrica * 100) / 100,
      JSON.stringify(s.clientes || []),
      JSON.stringify(s.comentarios || []),
    ];
  });
  overwrite(sheet(SH_SOL, SOL_HEADERS), SOL_HEADERS, solRows);

  var cliRows = clientes.map(function (c) {
    return [c.id, c.nombre, c.cse, Number(c.uf) || 0];
  });
  overwrite(sheet(SH_CLI, CLI_HEADERS), CLI_HEADERS, cliRows);
}

function g_(s, cse, crit) {
  return s.scores && s.scores[cse] ? s.scores[cse][crit] : null;
}

// Celda vacía = sin evaluar (null); 0 = evaluado como nulo
function cellScore(v) {
  return (v === '' || v === null || v === undefined) ? null : (Number(v) || 0);
}
function scCell(s, cse, crit) {
  var v = g_(s, cse, crit);
  return (v === null || v === undefined || v === '') ? '' : (Number(v) || 0);
}

function overwrite(s, headers, dataRows) {
  s.clear();
  s.appendRow(headers);
  if (dataRows.length) s.getRange(2, 1, dataRows.length, headers.length).setValues(dataRows);
}

function num(v) { return Number(v) || 0; }

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
