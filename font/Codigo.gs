/**
 * @OnlyCurrentDoc
 * Applica'T Primaria · guarda el progreso en esta hoja y lo comparte entre dispositivos.
 * Cada usuario tiene su clave en la pestaña «Ajustes»: B1 (alumna) y B4 (adulto). La clave dice quién es. Sin clave no se lee ni se guarda nada.
 * Los nombres se escriben en la pestaña «Usuarios». Resultados: de cada uno. Agenda y avisos: de la familia.
 */
var CAB = {
  'Registro': ['Fecha', 'Dispositivo', 'Tema', 'Actividad', 'Zona', 'Aciertos', 'Preguntas', 'Nota', 'Fallos', 'Id', 'Asignatura', 'Usuario', 'Código usuario'],
  'Progreso': ['Tema', 'Actividad', 'Pieza', 'Ahora', 'Veces fallada', 'Última vez', 'Código', 'Marca', 'Usuario', 'Código usuario'],
  'Usuarios': ['Nombre', 'Código', 'Clave'],
  'Agenda': ['Tipo', 'Texto', 'Fecha', 'Hecho', 'Id', 'Huella', 'Marca']
};

// Una palabra con mayúscula inicial: Examen, Deberes, Trabajo, Excursión, Fiesta, Otro, Aviso…
var TIPO = /^[A-ZÁÉÍÓÚÑ][a-záéíóúñ]{2,14}$/;

// Crea la pestaña si falta. En «Agenda» se puede escribir a mano: Tipo, Texto y Fecha (los avisos no llevan fecha).
function hoja(h, n) {
  var s = h.getSheetByName(n);
  if (s) return s;
  s = h.insertSheet(n);
  s.getRange(1, 1, 1, CAB[n].length).setValues([CAB[n]]).setFontWeight('bold').setBackground('#6A47F0').setFontColor('#FFFFFF');
  s.setFrozenRows(1);
  if (n === 'Usuarios') { s.getRange('A2:A').setNumberFormat('@'); s.getRange(2, 1, 2, 3).setValues([['Alumna', 'a', 'Ajustes, celda B1'], ['Adulto', 'b', 'Ajustes, celda B4']]); s.setColumnWidth(3, 180); }
  if (n === 'Agenda') { s.getRange('B2:B').setNumberFormat('@'); s.getRange('C2:C').setNumberFormat('dd/mm/yyyy'); s.setColumnWidth(2, 320); s.hideColumns(5, 3); }
  return s;
}

function preparar() {
  var h = SpreadsheetApp.getActive();
  hoja(h, 'Agenda'); hoja(h, 'Usuarios');
  ['Registro', 'Progreso'].forEach(function (n) {
    var s = h.getSheetByName(n) || h.insertSheet(n);
    s.getRange(1, 1, 1, CAB[n].length).setValues([CAB[n]]).setFontWeight('bold').setBackground('#6A47F0').setFontColor('#FFFFFF');
    s.setFrozenRows(1);
  });
  h.getSheetByName('Registro').getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm');
  h.getSheetByName('Progreso').getRange('F2:F').setNumberFormat('dd/mm/yyyy hh:mm');
  h.getSheetByName('Registro').getRange('H2:H').setNumberFormat('0.0');
  h.getSheetByName('Registro').hideColumns(10);
  h.getSheetByName('Registro').hideColumns(13);
  h.getSheetByName('Progreso').hideColumns(10);
  h.getSheetByName('Progreso').hideColumns(7, 2);
  var a = h.getSheetByName('Ajustes') || h.insertSheet('Ajustes');
  a.getRange('A1').setValue('Clave familiar').setFontWeight('bold');
  a.getRange('B1').setNumberFormat('@').setBackground('#FFF4DC');
  a.getRange('A2').setValue('Escríbela en B1 (8 caracteres o más) y después en la app de cada dispositivo. No uses una contraseña que ya tengas.');
  a.setColumnWidth(1, 160).setColumnWidth(2, 260);
  adulto(h);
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
    var ad = false, u = 'a', ca = adulto(h), v = String(p.clave || '').trim();
    if (ca.length >= 8 && ca !== clave && v === ca) { u = 'b'; ad = true; }
    else if (v !== clave) { c.put('malos', String(malos + 1), 600); return sal({ ok: false, error: 'clave' }); }
    var l = LockService.getScriptLock();
    l.waitLock(20000);
    try { return sal(guardar(h, p, ad, u)); } finally { SpreadsheetApp.flush(); l.releaseLock(); }
  } catch (err) { return sal({ ok: false, error: 'fallo' }); }
}

// Segunda clave (Ajustes, B4): la del adulto. Solo con ella se pueden escribir avisos y ver los resultados de los demás
function adulto(h) {
  var s = h.getSheetByName('Ajustes');
  if (!s.getRange('A4').getDisplayValue()) {
    s.getRange('A4').setValue('Clave de adulto').setFontWeight('bold');
    s.getRange('B4').setNumberFormat('@').setBackground('#FFF4DC');
    s.getRange('A5').setValue('Solo para ti: con ella entras en la app con tu usuario. 8 caracteres o más y distinta de la familiar.');
  }
  return String(s.getRange('B4').getDisplayValue()).trim();
}

function nombres(h) {
  var s = hoja(h, 'Usuarios'), n = { a: 'Alumna', b: 'Adulto' };
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(function (f) { if (n[f[1]] && String(f[0]).trim()) n[f[1]] = String(f[0]).trim().slice(0, 20); });
  return n;
}

function guardar(h, p, ad, u) {
  var nom = nombres(h);
  var reg = h.getSheetByName('Registro'), pro = h.getSheetByName('Progreso');
  var filas = pro.getLastRow() > 1 ? pro.getRange(2, 1, pro.getLastRow() - 1, 10).getValues() : [];
  var pos = {}; filas.forEach(function (f, i) { pos[(f[9] || 'a') + ':' + f[6]] = i; });
  var hist = reg.getLastRow() > 1 ? reg.getRange(2, 1, reg.getLastRow() - 1, 13).getValues() : [];
  var vistos = {}; hist.forEach(function (f) { vistos[f[9]] = 1; });
  if (!reg.getRange('M1').getDisplayValue()) {
    reg.getRange(1, 1, 1, 13).setValues([CAB.Registro]).setFontWeight('bold').setBackground('#6A47F0').setFontColor('#FFFFFF');
    pro.getRange(1, 1, 1, 10).setValues([CAB.Progreso]).setFontWeight('bold').setBackground('#6A47F0').setFontColor('#FFFFFF');
  }
  var cambia = false, ahora = Date.now();
  var est = p.est || {};
  Object.keys(est).slice(0, 2000).forEach(function (k) {
    if (!/^[a-z0-9]{1,12}(\.[a-z0-9-]{1,24}){1,3}$/.test(k)) return;
    var v = est[k], t = Math.min(Number(v[1]) || 1, ahora), i = pos[u + ':' + k];
    if (i === undefined) { i = pos[u + ':' + k] = filas.length; filas.push([txt(v[2]), txt(v[3]), txt(v[4]), '', 0, '', k, 0, nom[u], u]); }
    if (t >= Number(filas[i][7])) { filas[i][3] = v[0] ? 'Bien' : 'Mal'; filas[i][7] = t; filas[i][5] = t > 1 ? new Date(t) : ''; cambia = true; }
  });
  var nuevas = [];
  (p.ron || []).slice(0, 200).forEach(function (r) {
    var id = txt(r.id);
    if (!id || vistos[id]) return;
    vistos[id] = 1;
    var b = Math.max(0, Number(r.b) || 0), n = Math.max(1, Number(r.n) || 1);
    nuevas.push([new Date(Math.min(Number(r.t) || ahora, ahora)), txt(p.dis), txt(r.m), txt(r.a), txt(r.z), b, n, Math.round(100 * b / n) / 10, txt((r.fn || []).join(', '), 1500), id, txt(r.s), nom[u], u]);
    (r.f || []).forEach(function (k) { var q = pos[u + ':' + k]; if (q !== undefined) { filas[q][4] = Number(filas[q][4]) + 1; cambia = true; } });
  });
  if (nuevas.length) reg.getRange(reg.getLastRow() + 1, 1, nuevas.length, 13).setValues(nuevas);
  if (cambia) pro.getRange(2, 1, filas.length, 10).setValues(filas);
  var out = {}, ex = {};
  filas.forEach(function (f) { if ((f[9] || 'a') === u) out[f[6]] = [f[3] === 'Bien' ? 1 : 0, Number(f[7])]; });
  var todo = hist.concat(nuevas), de = function (w) { return todo.filter(function (f) { return (f[12] || 'a') === w; }); };
  de(u).forEach(function (f) { if (f[3] === 'Examen') { var z = f[2] + '|' + f[4]; ex[z] = Math.max(ex[z] || 0, Number(f[7])); } });
  var rondas = function (w) { return de(w).slice(-300).map(function (f) {
    return { t: new Date(f[0]).getTime(), dis: f[1], m: f[2], a: f[3], z: f[4], b: Number(f[5]), n: Number(f[6]), fn: f[8] ? String(f[8]).split(', ') : [], id: String(f[9]) };
  }); };
  var otros = ad ? Object.keys(nom).filter(function (w) { return w !== u; }).map(function (w) { return { u: w, n: nom[w], his: rondas(w) }; }) : [];
  return { ok: true, est: out, ex: ex, his: rondas(u), ad: ad, yo: { u: u, n: nom[u], ad: ad ? 1 : 0 }, otros: otros, not: agenda(h, p.not || [], ahora, ad) };
}

function agenda(h, cambios, ahora, ad) {
  var s = hoja(h, 'Agenda'), zona = h.getSpreadsheetTimeZone(), n0 = s.getLastRow() - 1, sucio = false;
  var fecha = function (v) { if (v instanceof Date) return Utilities.formatDate(v, zona, 'yyyy-MM-dd'); var m = /^\d{4}-\d\d-\d\d$/.exec(String(v)); return m ? m[0] : ''; };
  var hue = function (o) { return [o.k, o.x, o.f, o.h].join('|'); };
  var l = (n0 > 0 ? s.getRange(2, 1, n0, 7).getValues() : []).filter(function (f) { return String(f[1]).trim(); }).map(function (f, j) {
    var k = String(f[0]).trim(), o = { k: TIPO.test(k) ? k : (f[2] ? 'Otro' : 'Aviso'), x: String(f[1]).slice(0, 300), f: fecha(f[2]), h: /^s/i.test(String(f[3])) ? 1 : 0, i: String(f[4]), t: Number(f[6]) || 0 };
    if (!o.i) { o.i = 'h' + ahora.toString(36) + j; sucio = true; }
    if (String(f[5]) !== hue(o)) { o.t = ahora; sucio = true; }   // escrito o cambiado a mano en la hoja
    return o;
  });
  cambios.slice(0, 200).forEach(function (c) {
    var i = String(c.i || ''), t = Math.min(Number(c.t) || 1, ahora), j = -1;
    if (!/^[a-z0-9]{3,30}$/.test(i)) return;
    l.forEach(function (o, q) { if (o.i === i) j = q; });
    if (j >= 0 && l[j].t > t) return;
    if (!ad && (c.k === 'Aviso' || (j >= 0 && l[j].k === 'Aviso'))) return;
    sucio = true;
    if (c.del) { if (j >= 0) l.splice(j, 1); return; }
    var o = { k: TIPO.test(c.k) ? c.k : 'Otro', x: String(c.x || '').slice(0, 300), f: fecha(c.f), h: c.h ? 1 : 0, i: i, t: t };
    if (j >= 0) l[j] = o; else l.push(o);
  });
  if (sucio) {
    if (n0 > 0) s.getRange(2, 1, n0, 7).clearContent();
    if (l.length) s.getRange(2, 1, l.length, 7).setValues(l.map(function (o) { return [o.k, txt(o.x, 301), o.f, o.h ? 'Sí' : '', o.i, txt(hue(o), 400), o.t]; }));
  }
  return l;
}

function txt(s, n) { s = String(s == null ? '' : s).slice(0, n || 60); return /^[=+\-@\t\r]/.test(s) ? "'" + s : s; }
function sal(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
