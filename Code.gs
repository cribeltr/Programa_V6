/**
 * PMP 2026 - Backend Google Apps Script
 *
 * Despliegue:
 * 1. Abrir el Google Sheet vinculado (puede estar en blanco).
 * 2. Extensiones -> Apps Script. Borrar el contenido por defecto.
 * 3. Pegar este archivo completo. Guardar.
 * 4. Desplegar -> Nueva implementacion -> Tipo: Aplicacion web.
 *    - Ejecutar como: Yo.
 *    - Quien tiene acceso: Cualquier usuario (o "Cualquiera con el enlace").
 * 5. Autorizar permisos.
 * 6. Copiar la URL del Web App.
 * 7. En index.html -> Configuracion: pegar el ID del Sheet y la URL del Web App.
 *
 * Las llamadas POST llegan como text/plain (sin preflight CORS) y se parsean con JSON.parse.
 * Todas las escrituras usan LockService para evitar condiciones de carrera.
 */

var SHEETS = {
  equipos: 'equipos',
  programacion: 'programacion',
  registro: 'registro',
  eventos: 'eventos',
  pendientes: 'pendientes',
  tareas_pendientes: 'tareas_pendientes',
  actualizaciones_pendientes: 'actualizaciones_pendientes',
  asignaciones: 'asignaciones',
  meta: 'meta'
};

var SCHEMA = {
  equipos: ['equipo_id','n_carpeta','n_inventario','equipo','servicio','unidad','ubicacion','procedencia','marca','modelo','serie','anio_instalacion','vida_util_residual','clasificacion','enu_baja','frecuencia_mp','es_slot_disponible','updated_at'],
  programacion: ['equipo_id','anio','enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre','updated_at'],
  registro: ['equipo_id','anio','mes','programacion','resultado','ejecutor','updated_at'],
  eventos: ['evento_id','equipo_id','tipo','fecha','resultado','ejecutor','observaciones','estado_equipo','n_envio','empresa','folio','folio_guia','comentario','estado_st','created_at'],
  pendientes: ['pendiente_id','equipo_id','origen','tipo','descripcion','estado','ejecutor','fecha_creacion','fecha_compromiso','ultima_actualizacion','payload'],
  tareas_pendientes: ['tarea_id','pendiente_id','descripcion','hecho','fecha_creacion'],
  actualizaciones_pendientes: ['actualizacion_id','pendiente_id','fecha','autor','texto'],
  asignaciones: ['equipo_id','anio','mes','responsable','updated_at'],
  meta: ['clave','valor','updated_at']
};

// Campos cuya modificacion genera un evento de tipo 'actualizacion_equipo'.
var CAMPOS_CRITICOS = ['servicio','n_inventario','serie','frecuencia_mp'];

function _ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function _getSheet(name) {
  var ss = _ss();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    var headers = SCHEMA[name];
    if (headers) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    }
  } else {
    var headers = SCHEMA[name];
    if (headers) {
      var firstRow = sh.getRange(1, 1, 1, Math.max(headers.length, sh.getLastColumn() || 1)).getValues()[0];
      var needsHeader = false;
      for (var i = 0; i < headers.length; i++) {
        if (firstRow[i] !== headers[i]) { needsHeader = true; break; }
      }
      if (needsHeader) {
        sh.getRange(1, 1, 1, headers.length).setValues([headers]);
        sh.setFrozenRows(1);
      }
    }
  }
  return sh;
}

// Devuelve true si todas las celdas no-clave estan vacias.
function _rowIsEmpty(row, headers) {
  for (var i = 0; i < headers.length; i++) {
    var h = headers[i];
    // 'updated_at' no cuenta como dato; tampoco los IDs si son los unicos rellenos.
    if (h === 'updated_at') continue;
    var v = row[i];
    if (v !== '' && v !== null && v !== undefined) return false;
  }
  return true;
}

function _readAll(name) {
  var sh = _getSheet(name);
  var lastRow = sh.getLastRow();
  var headers = SCHEMA[name];
  if (!headers) return [];
  if (lastRow < 2) return [];
  var values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var out = [];
  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    if (_rowIsEmpty(row, headers)) continue;
    var obj = {};
    for (var c = 0; c < headers.length; c++) {
      var v = row[c];
      if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
      obj[headers[c]] = v;
    }
    out.push(obj);
  }
  return out;
}

function _writeAll(name, rows) {
  var sh = _getSheet(name);
  var headers = SCHEMA[name];
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, headers.length).clearContent();
  if (!rows.length) return;
  var values = rows.map(function(o){
    return headers.map(function(h){ return o[h] !== undefined && o[h] !== null ? o[h] : ''; });
  });
  sh.getRange(2, 1, values.length, headers.length).setValues(values);
}

function _appendRows(name, rows) {
  if (!rows || !rows.length) return;
  var sh = _getSheet(name);
  var headers = SCHEMA[name];
  var values = rows.map(function(o){
    return headers.map(function(h){ return o[h] !== undefined && o[h] !== null ? o[h] : ''; });
  });
  sh.getRange(sh.getLastRow() + 1, 1, values.length, headers.length).setValues(values);
}

function _upsertByKey(name, rows, keyFn) {
  var sh = _getSheet(name);
  var headers = SCHEMA[name];
  if (!headers) throw new Error('Hoja sin schema: ' + name);
  var existing = _readAll(name);
  var idx = {};
  for (var i = 0; i < existing.length; i++) idx[keyFn(existing[i])] = i;
  for (var j = 0; j < rows.length; j++) {
    var k = keyFn(rows[j]);
    if (idx[k] !== undefined) {
      var merged = existing[idx[k]];
      for (var f in rows[j]) merged[f] = rows[j][f];
      existing[idx[k]] = merged;
    } else {
      existing.push(rows[j]);
      idx[k] = existing.length - 1;
    }
  }
  _writeAll(name, existing);
}

// Elimina filas que cumplan el predicado. Devuelve el numero de filas borradas.
function _deleteWhere(name, predicate) {
  var existing = _readAll(name);
  var kept = [];
  var deleted = 0;
  for (var i = 0; i < existing.length; i++) {
    if (predicate(existing[i])) { deleted++; }
    else kept.push(existing[i]);
  }
  if (deleted > 0) _writeAll(name, kept);
  return deleted;
}

function _nowIso() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
}

function _uid(prefix) {
  return prefix + '_' + new Date().getTime() + '_' + Math.floor(Math.random() * 10000);
}

function _json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function _log(msg) {
  try { Logger.log('[PMP] ' + msg); } catch (e) { /* ignore */ }
}

// Envuelve una operacion de escritura con LockService.
function _withLock(fn) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    return fn();
  } finally {
    try { lock.releaseLock(); } catch (e) { /* ignore */ }
  }
}

function doGet(e) {
  var action = 'ping';
  try {
    action = (e && e.parameter && e.parameter.action) || 'ping';
    switch (action) {
      case 'ping': return _json({ok:true, action:action, pong:true, time:_nowIso()});
      case 'getAll': return _json({ok:true, action:action, data:{
        equipos: _readAll(SHEETS.equipos),
        programacion: _readAll(SHEETS.programacion),
        registro: _readAll(SHEETS.registro),
        eventos: _readAll(SHEETS.eventos),
        pendientes: _readAll(SHEETS.pendientes),
        tareas: _readAll(SHEETS.tareas_pendientes),
        actualizaciones: _readAll(SHEETS.actualizaciones_pendientes),
        asignaciones: _readAll(SHEETS.asignaciones),
        meta: _readAll(SHEETS.meta)
      }});
      case 'getEquipos': return _json({ok:true, action:action, data:_readAll(SHEETS.equipos)});
      case 'getProgramacion': return _json({ok:true, action:action, data:_readAll(SHEETS.programacion)});
      case 'getRegistro': return _json({ok:true, action:action, data:_readAll(SHEETS.registro)});
      case 'getEventos': return _json({ok:true, action:action, data:_readAll(SHEETS.eventos)});
      case 'getPendientes': return _json({ok:true, action:action, data:{
        pendientes:_readAll(SHEETS.pendientes),
        tareas:_readAll(SHEETS.tareas_pendientes),
        actualizaciones:_readAll(SHEETS.actualizaciones_pendientes)
      }});
      case 'getAsignaciones': return _json({ok:true, action:action, data:_readAll(SHEETS.asignaciones)});
      case 'getMeta': return _json({ok:true, action:action, data:_readAll(SHEETS.meta)});
      default: return _json({ok:false, action:action, error:'accion desconocida: '+action});
    }
  } catch (err) {
    _log('doGet error: ' + err);
    return _json({ok:false, action:action, error:String(err)});
  }
}

function doPost(e) {
  var action = '';
  try {
    var body = JSON.parse(e.postData.contents);
    action = body.action;
    switch (action) {
      case 'saveEquipos': return _saveEquipos(body, action);
      case 'saveProgramacion': return _saveProgramacion(body, action);
      case 'saveRegistro': return _saveRegistro(body, action);
      case 'addEvento': return _addEvento(body, action);
      case 'deleteEvento': return _deleteEvento(body, action);
      case 'addPendiente': return _addPendiente(body, action);
      case 'updatePendiente': return _updatePendiente(body, action);
      case 'deletePendiente': return _deletePendiente(body, action);
      case 'bulkUpdatePendientes': return _bulkUpdatePendientes(body, action);
      case 'addTareaPendiente': return _addTareaPendiente(body, action);
      case 'addActualizacionPendiente': return _addActualizacionPendiente(body, action);
      case 'saveAsignaciones': return _saveAsignaciones(body, action);
      case 'applyDiff': return _applyDiff(body, action);
      case 'setMeta': return _setMeta(body, action);
      case 'bulkImport': return _bulkImport(body, action);
      case 'clearSheet': return _clearSheet(body, action);
      default: return _json({ok:false, action:action, error:'accion desconocida: '+action});
    }
  } catch (err) {
    _log('doPost error (' + action + '): ' + err);
    return _json({ok:false, action:action, error:String(err)});
  }
}

// ===== Equipos =====

function _saveEquipos(body, action) {
  return _withLock(function() {
    var rawRows = body.rows || [];
    var rows = [];
    var skipped = 0;
    var existing = _readAll(SHEETS.equipos);
    var byId = {};
    for (var i = 0; i < existing.length; i++) byId[String(existing[i].equipo_id)] = existing[i];

    var eventosNuevos = [];

    for (var j = 0; j < rawRows.length; j++) {
      var r = rawRows[j];
      if (!r || !r.equipo_id) {
        skipped++;
        _log('saveEquipos: fila sin equipo_id, ignorada. ' + JSON.stringify(r));
        continue;
      }
      // Preservar campos de estado mantenidos por backend si existian.
      var prev = byId[String(r.equipo_id)];
      if (prev) {
        // Detectar cambios criticos y registrar evento.
        for (var k = 0; k < CAMPOS_CRITICOS.length; k++) {
          var campo = CAMPOS_CRITICOS[k];
          var antes = prev[campo];
          var nuevo = r[campo];
          if (antes !== undefined && nuevo !== undefined && String(antes) !== String(nuevo)) {
            eventosNuevos.push({
              evento_id: _uid('ev'),
              equipo_id: r.equipo_id,
              tipo: 'actualizacion_equipo',
              fecha: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
              comentario: JSON.stringify({campo: campo, anterior: antes, nuevo: nuevo}),
              created_at: _nowIso()
            });
          }
        }
      }
      r.updated_at = _nowIso();
      rows.push(r);
    }
    if (rows.length) _upsertByKey(SHEETS.equipos, rows, function(r){ return r.equipo_id; });
    if (eventosNuevos.length) _appendRows(SHEETS.eventos, eventosNuevos);
    return _json({ok:true, action:action, count:rows.length, skipped:skipped, eventos:eventosNuevos.length});
  });
}

function _saveProgramacion(body, action) {
  return _withLock(function() {
    var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
    _upsertByKey(SHEETS.programacion, rows, function(r){ return r.equipo_id + '|' + r.anio; });
    return _json({ok:true, action:action, count:rows.length});
  });
}

function _saveRegistro(body, action) {
  return _withLock(function() {
    var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
    _upsertByKey(SHEETS.registro, rows, function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
    return _json({ok:true, action:action, count:rows.length});
  });
}

// ===== Eventos =====

// Nota: se entra al lock externo; aqui usamos las primitivas _appendRows / _upsertByKey
// directamente para no anidar locks. addEvento es una unica unidad transaccional.
function _addEvento(body, action) {
  return _withLock(function() {
    var ev = body.row || {};
    if (!ev.evento_id) ev.evento_id = _uid('ev');
    ev.created_at = _nowIso();
    _appendRows(SHEETS.eventos, [ev]);

    if (ev.tipo === 'mp' && ev.fecha && ev.equipo_id) {
      var d = new Date(ev.fecha);
      var mes = d.getMonth() + 1;
      var anio = d.getFullYear();
      var reg = _readAll(SHEETS.registro);
      var found = null;
      for (var i = 0; i < reg.length; i++) {
        if (reg[i].equipo_id === ev.equipo_id && Number(reg[i].anio) === anio && Number(reg[i].mes) === mes) { found = reg[i]; break; }
      }
      if (!found) {
        found = { equipo_id: ev.equipo_id, anio: anio, mes: mes, programacion: 'RA', resultado: ev.resultado || '', ejecutor: ev.ejecutor || '' };
      } else {
        found.resultado = ev.resultado || '';
        found.ejecutor = ev.ejecutor || '';
      }
      found.updated_at = _nowIso();
      _upsertByKey(SHEETS.registro, [found], function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
    }
    return _json({ok:true, action:action, evento_id:ev.evento_id});
  });
}

function _deleteEvento(body, action) {
  return _withLock(function() {
    var id = String(body.evento_id || '').trim();
    if (!id) return _json({ok:false, action:action, error:'evento_id requerido'});
    var n = _deleteWhere(SHEETS.eventos, function(r){ return String(r.evento_id) === id; });
    return _json({ok:true, action:action, count:n});
  });
}

// ===== Pendientes =====

function _addPendiente(body, action) {
  return _withLock(function() {
    var p = body.row || {};
    if (!p.pendiente_id) p.pendiente_id = _uid('p');
    if (!p.fecha_creacion) p.fecha_creacion = _nowIso();
    p.ultima_actualizacion = _nowIso();
    _appendRows(SHEETS.pendientes, [p]);
    return _json({ok:true, action:action, pendiente_id:p.pendiente_id});
  });
}

function _updatePendiente(body, action) {
  return _withLock(function() {
    var p = body.row || {};
    p.ultima_actualizacion = _nowIso();
    _upsertByKey(SHEETS.pendientes, [p], function(r){ return r.pendiente_id; });
    return _json({ok:true, action:action});
  });
}

function _deletePendiente(body, action) {
  return _withLock(function() {
    var id = String(body.pendiente_id || '').trim();
    if (!id) return _json({ok:false, action:action, error:'pendiente_id requerido'});
    var n = _deleteWhere(SHEETS.pendientes, function(r){ return String(r.pendiente_id) === id; });
    var t = _deleteWhere(SHEETS.tareas_pendientes, function(r){ return String(r.pendiente_id) === id; });
    var a = _deleteWhere(SHEETS.actualizaciones_pendientes, function(r){ return String(r.pendiente_id) === id; });
    return _json({ok:true, action:action, count:n, tareas:t, actualizaciones:a});
  });
}

// Actualiza en lote varios pendientes. body: {ids:[...], patch:{estado:'resuelto', ...}}
function _bulkUpdatePendientes(body, action) {
  return _withLock(function() {
    var ids = (body.ids || []).map(function(s){ return String(s).trim(); });
    var patch = body.patch || {};
    if (!ids.length) return _json({ok:true, action:action, count:0});
    var idSet = {};
    for (var i = 0; i < ids.length; i++) idSet[ids[i]] = true;
    var existing = _readAll(SHEETS.pendientes);
    var changed = 0;
    var now = _nowIso();
    for (var r = 0; r < existing.length; r++) {
      var key = String(existing[r].pendiente_id != null ? existing[r].pendiente_id : '').trim();
      if (!idSet[key]) continue;
      for (var f in patch) existing[r][f] = patch[f];
      existing[r].ultima_actualizacion = now;
      changed++;
    }
    if (changed > 0) _writeAll(SHEETS.pendientes, existing);
    _log('bulkUpdatePendientes: ids=' + ids.length + ' changed=' + changed);
    return _json({ok:true, action:action, count:changed, requested:ids.length});
  });
}

function _addTareaPendiente(body, action) {
  return _withLock(function() {
    var t = body.row || {};
    if (!t.tarea_id) t.tarea_id = _uid('t');
    if (!t.fecha_creacion) t.fecha_creacion = _nowIso();
    _appendRows(SHEETS.tareas_pendientes, [t]);
    return _json({ok:true, action:action, tarea_id:t.tarea_id});
  });
}

function _addActualizacionPendiente(body, action) {
  return _withLock(function() {
    var a = body.row || {};
    if (!a.actualizacion_id) a.actualizacion_id = _uid('a');
    if (!a.fecha) a.fecha = _nowIso();
    _appendRows(SHEETS.actualizaciones_pendientes, [a]);
    return _json({ok:true, action:action, actualizacion_id:a.actualizacion_id});
  });
}

// ===== Asignaciones =====

function _saveAsignaciones(body, action) {
  return _withLock(function() {
    var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
    _upsertByKey(SHEETS.asignaciones, rows, function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
    return _json({ok:true, action:action, count:rows.length});
  });
}

// ===== Diff / Meta / Bulk =====

function _applyDiff(body, action) {
  return _withLock(function() {
    var p = body.pendiente || {};
    var apply = body.apply || {};
    if (apply.equipos && apply.equipos.length) _upsertByKey(SHEETS.equipos, apply.equipos.map(function(r){ r.updated_at = _nowIso(); return r; }), function(r){ return r.equipo_id; });
    if (apply.programacion && apply.programacion.length) _upsertByKey(SHEETS.programacion, apply.programacion.map(function(r){ r.updated_at = _nowIso(); return r; }), function(r){ return r.equipo_id + '|' + r.anio; });
    if (apply.registro && apply.registro.length) _upsertByKey(SHEETS.registro, apply.registro.map(function(r){ r.updated_at = _nowIso(); return r; }), function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
    if (p && p.pendiente_id) {
      p.estado = p.estado || 'resuelto';
      p.ultima_actualizacion = _nowIso();
      _upsertByKey(SHEETS.pendientes, [p], function(r){ return r.pendiente_id; });
    }
    return _json({ok:true, action:action});
  });
}

function _setMeta(body, action) {
  return _withLock(function() {
    var rows = (body.rows || []).map(function(r){
      var v = r.valor;
      if (v === undefined || v === null) v = '';
      r.valor = (typeof v === 'object') ? JSON.stringify(v) : String(v);
      r.updated_at = _nowIso();
      return r;
    });
    _upsertByKey(SHEETS.meta, rows, function(r){ return r.clave; });
    return _json({ok:true, action:action, count:rows.length});
  });
}

function _bulkImport(body, action) {
  return _withLock(function() {
    var data = body.data || {};
    var overwrite = !!body.overwrite;
    function go(name, rows, keyFn) {
      if (!rows) return 0;
      rows = rows.map(function(r){ r.updated_at = _nowIso(); return r; });
      if (overwrite) _writeAll(name, rows);
      else _upsertByKey(name, rows, keyFn);
      return rows.length;
    }
    var e = go(SHEETS.equipos, data.equipos, function(r){ return r.equipo_id; });
    var p = go(SHEETS.programacion, data.programacion, function(r){ return r.equipo_id + '|' + r.anio; });
    var r = go(SHEETS.registro, data.registro, function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
    return _json({ok:true, action:action, equipos:e, programacion:p, registro:r});
  });
}

// Deja una hoja con solo su header. Util para resets controlados.
function _clearSheet(body, action) {
  return _withLock(function() {
    var name = String(body.sheet || '').trim();
    var valid = false;
    for (var k in SHEETS) if (SHEETS[k] === name) { valid = true; break; }
    if (!valid) return _json({ok:false, action:action, error:'sheet invalido: ' + name});
    _writeAll(name, []);
    return _json({ok:true, action:action, sheet:name});
  });
}
