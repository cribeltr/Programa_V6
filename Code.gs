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
    if (row.every(function(v){ return v === '' || v === null; })) continue;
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
  var existing = _readAll(name);
  var idx = {};
  for (var i = 0; i < existing.length; i++) idx[keyFn(existing[i])] = i;
  for (var j = 0; j < rows.length; j++) {
    var k = keyFn(rows[j]);
    if (idx[k] !== undefined) {
      // merge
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

function _nowIso() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
}

function _uid(prefix) {
  return prefix + '_' + new Date().getTime() + '_' + Math.floor(Math.random() * 10000);
}

function _json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'ping';
    switch (action) {
      case 'ping': return _json({ok:true, pong:true, time:_nowIso()});
      case 'getAll': return _json({ok:true, data:{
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
      case 'getEquipos': return _json({ok:true, data:_readAll(SHEETS.equipos)});
      case 'getProgramacion': return _json({ok:true, data:_readAll(SHEETS.programacion)});
      case 'getRegistro': return _json({ok:true, data:_readAll(SHEETS.registro)});
      case 'getEventos': return _json({ok:true, data:_readAll(SHEETS.eventos)});
      case 'getPendientes': return _json({ok:true, data:{
        pendientes:_readAll(SHEETS.pendientes),
        tareas:_readAll(SHEETS.tareas_pendientes),
        actualizaciones:_readAll(SHEETS.actualizaciones_pendientes)
      }});
      case 'getAsignaciones': return _json({ok:true, data:_readAll(SHEETS.asignaciones)});
      case 'getMeta': return _json({ok:true, data:_readAll(SHEETS.meta)});
      default: return _json({ok:false, error:'accion desconocida: '+action});
    }
  } catch (err) {
    return _json({ok:false, error:String(err)});
  }
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action;
    switch (action) {
      case 'saveEquipos': return _saveEquipos(body);
      case 'saveProgramacion': return _saveProgramacion(body);
      case 'saveRegistro': return _saveRegistro(body);
      case 'addEvento': return _addEvento(body);
      case 'addPendiente': return _addPendiente(body);
      case 'updatePendiente': return _updatePendiente(body);
      case 'addTareaPendiente': return _addTareaPendiente(body);
      case 'addActualizacionPendiente': return _addActualizacionPendiente(body);
      case 'saveAsignaciones': return _saveAsignaciones(body);
      case 'applyDiff': return _applyDiff(body);
      case 'setMeta': return _setMeta(body);
      case 'bulkImport': return _bulkImport(body);
      default: return _json({ok:false, error:'accion desconocida: '+action});
    }
  } catch (err) {
    return _json({ok:false, error:String(err)});
  }
}

function _saveEquipos(body) {
  var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
  _upsertByKey(SHEETS.equipos, rows, function(r){ return r.equipo_id; });
  return _json({ok:true, count:rows.length});
}

function _saveProgramacion(body) {
  var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
  _upsertByKey(SHEETS.programacion, rows, function(r){ return r.equipo_id + '|' + r.anio; });
  return _json({ok:true, count:rows.length});
}

function _saveRegistro(body) {
  var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
  _upsertByKey(SHEETS.registro, rows, function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
  return _json({ok:true, count:rows.length});
}

function _addEvento(body) {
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
  return _json({ok:true, evento_id:ev.evento_id});
}

function _addPendiente(body) {
  var p = body.row || {};
  if (!p.pendiente_id) p.pendiente_id = _uid('p');
  if (!p.fecha_creacion) p.fecha_creacion = _nowIso();
  p.ultima_actualizacion = _nowIso();
  _appendRows(SHEETS.pendientes, [p]);
  return _json({ok:true, pendiente_id:p.pendiente_id});
}

function _updatePendiente(body) {
  var p = body.row || {};
  p.ultima_actualizacion = _nowIso();
  _upsertByKey(SHEETS.pendientes, [p], function(r){ return r.pendiente_id; });
  return _json({ok:true});
}

function _addTareaPendiente(body) {
  var t = body.row || {};
  if (!t.tarea_id) t.tarea_id = _uid('t');
  if (!t.fecha_creacion) t.fecha_creacion = _nowIso();
  _appendRows(SHEETS.tareas_pendientes, [t]);
  return _json({ok:true, tarea_id:t.tarea_id});
}

function _addActualizacionPendiente(body) {
  var a = body.row || {};
  if (!a.actualizacion_id) a.actualizacion_id = _uid('a');
  if (!a.fecha) a.fecha = _nowIso();
  _appendRows(SHEETS.actualizaciones_pendientes, [a]);
  return _json({ok:true, actualizacion_id:a.actualizacion_id});
}

function _saveAsignaciones(body) {
  var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
  _upsertByKey(SHEETS.asignaciones, rows, function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
  return _json({ok:true, count:rows.length});
}

function _applyDiff(body) {
  // Aplica una decision sobre un pendiente diff_carga: marca como resuelto y/o escribe en la entidad destino.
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
  return _json({ok:true});
}

function _setMeta(body) {
  var rows = (body.rows || []).map(function(r){ r.updated_at = _nowIso(); return r; });
  _upsertByKey(SHEETS.meta, rows, function(r){ return r.clave; });
  return _json({ok:true});
}

function _bulkImport(body) {
  // Importacion masiva inicial: sobrescribe sheets si flag overwrite=true.
  var data = body.data || {};
  var overwrite = !!body.overwrite;
  function go(name, rows, keyFn) {
    if (!rows) return;
    rows = rows.map(function(r){ r.updated_at = _nowIso(); return r; });
    if (overwrite) _writeAll(name, rows);
    else _upsertByKey(name, rows, keyFn);
  }
  go(SHEETS.equipos, data.equipos, function(r){ return r.equipo_id; });
  go(SHEETS.programacion, data.programacion, function(r){ return r.equipo_id + '|' + r.anio; });
  go(SHEETS.registro, data.registro, function(r){ return r.equipo_id + '|' + r.anio + '|' + r.mes; });
  return _json({ok:true});
}
