/**
 * @OnlyCurrentDoc
 * Applica'T Primaria · guarda el progreso en esta hoja y lo comparte entre dispositivos.
 * La clave familiar se escribe en la pestaña «Ajustes», celda B1. Sin clave no se lee ni se guarda nada.
 */
var CAB = {
  'Registro': ['Fecha', 'Dispositivo', 'Mapa', 'Actividad', 'Zona', 'Aciertos', 'Preguntas', 'Nota', 'Fallos', 'Id'],
  'Progreso': ['Mapa', 'Actividad', 'Pieza', 'Ahora', 'Veces fallada', 'Última vez', 'Código', 'Marca']
};

function preparar() {
  var h = SpreadsheetApp.getActive();
  Object.keys(CAB).forEach(function (n) {
    var s = h.getSheetByName(n) || h.insertSheet(n);
    s.getRange(1, 1, 1, CAB[n].length).setValues([CAB[n]]).setFontWeight('bold').setBackground('#6A47F0').setFontColor('#FFFFFF');
    s.setFrozenRows(1);
  });
  h.getSheetByName('Registro').getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm');
  h.getSheetByName('Progreso').getRange('F2:F').setNumberFormat('dd/mm/yyyy hh:mm');
  h.getSheetByName('Registro').getRange('H2:H').setNumberFormat('0.0');
  h.getSheetByName('Registro').hideColumns(10);
  h.getSheetByName('Progreso').hideColumns(7, 2);
  var a = h.getSheetByName('Ajustes') || h.insertSheet('Ajustes');
  a.getRange('A1').setValue('Clave familiar').setFontWeight('bold');
  a.getRange('B1').setNumberFormat('@').setBackground('#FFF4DC');
  a.getRange('A2').setValue('Escríbela en B1 (8 caracteres o más) y después en la app de cada dispositivo. No uses una contraseña que ya tengas.');
  a.setColumnWidth(1, 160).setColumnWidth(2, 260);
  h.getSheets().forEach(function (s) { if (!CAB[s.getName()] && s.getName() !== 'Ajustes' && s.getLastRow() === 0) h.deleteSheet(s); });
}

function doGet() { return sal({ ok: true, app: 'applicat-primaria' }); }

function doPost(e) {
  try {
    var p = JSON.parse(e.postData.contents);
    var c = CacheService.getScriptCache(), malos = Number(c.get('malos') || 0);
    if (malos >= 30) return sal({ ok: false, error: 'espera' });
    var h = SpreadsheetApp.getActive();
    var clave = String(h.getSheetByName('Ajustes').getRange('B1').getDisplayValue()).trim();
    if (clave.length < 8) return sal({ ok: false, error: 'sinclave' });
    if (String(p.clave || '').trim() !== clave) { c.put('malos', String(malos + 1), 600); return sal({ ok: false, error: 'clave' }); }
    var l = LockService.getScriptLock();
    l.waitLock(20000);
    try { return sal(guardar(h, p)); } finally { SpreadsheetApp.flush(); l.releaseLock(); }
  } catch (err) { return sal({ ok: false, error: 'fallo' }); }
}

function guardar(h, p) {
  var reg = h.getSheetByName('Registro'), pro = h.getSheetByName('Progreso');
  var filas = pro.getLastRow() > 1 ? pro.getRange(2, 1, pro.getLastRow() - 1, 8).getValues() : [];
  var pos = {}; filas.forEach(function (f, i) { pos[f[6]] = i; });
  var hist = reg.getLastRow() > 1 ? reg.getRange(2, 1, reg.getLastRow() - 1, 10).getValues() : [];
  var vistos = {}; hist.forEach(function (f) { vistos[f[9]] = 1; });
  var cambia = false, ahora = Date.now();
  var est = p.est || {};
  Object.keys(est).slice(0, 600).forEach(function (k) {
    if (!/^[cp]\.(loc|nom|com|cap|esc)\.\d\d$/.test(k)) return;
    var v = est[k], t = Math.min(Number(v[1]) || 1, ahora), i = pos[k];
    if (i === undefined) { i = pos[k] = filas.length; filas.push([txt(v[2]), txt(v[3]), txt(v[4]), '', 0, '', k, 0]); }
    if (t >= Number(filas[i][7])) { filas[i][3] = v[0] ? 'Bien' : 'Mal'; filas[i][7] = t; filas[i][5] = t > 1 ? new Date(t) : ''; cambia = true; }
  });
  var nuevas = [];
  (p.ron || []).slice(0, 200).forEach(function (r) {
    var id = txt(r.id);
    if (!id || vistos[id]) return;
    vistos[id] = 1;
    var b = Math.max(0, Number(r.b) || 0), n = Math.max(1, Number(r.n) || 1);
    nuevas.push([new Date(Math.min(Number(r.t) || ahora, ahora)), txt(p.dis), txt(r.m), txt(r.a), txt(r.z), b, n, Math.round(100 * b / n) / 10, txt((r.fn || []).join(', '), 1500), id]);
    (r.f || []).forEach(function (k) { if (pos[k] !== undefined) { filas[pos[k]][4] = Number(filas[pos[k]][4]) + 1; cambia = true; } });
  });
  if (nuevas.length) reg.getRange(reg.getLastRow() + 1, 1, nuevas.length, 10).setValues(nuevas);
  if (cambia) pro.getRange(2, 1, filas.length, 8).setValues(filas);
  var out = {}, ex = {};
  filas.forEach(function (f) { out[f[6]] = [f[3] === 'Bien' ? 1 : 0, Number(f[7])]; });
  hist.concat(nuevas).forEach(function (f) { if (f[3] === 'Examen') { var z = f[2] + '|' + f[4]; ex[z] = Math.max(ex[z] || 0, Number(f[7])); } });
  return { ok: true, est: out, ex: ex };
}

function txt(s, n) { s = String(s == null ? '' : s).slice(0, n || 60); return /^[=+\-@\t\r]/.test(s) ? "'" + s : s; }
function sal(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
