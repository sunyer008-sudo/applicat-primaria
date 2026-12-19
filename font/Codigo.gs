/**
 * @OnlyCurrentDoc
 * Applica'T Primaria · guarda el progreso en esta hoja y lo comparte entre dispositivos.
 * Cada usuario tiene su clave en la pestaña «Ajustes»: B1 (alumna) y B4 (adulto). La clave dice quién es. Sin clave no se lee ni se guarda nada.
 * Los nombres se escriben en la pestaña «Usuarios». Resultados: de cada uno. Agenda y avisos: de la familia.
 */
var CAB = {
  'Registro': ['Fecha', 'Dispositivo', 'Tema', 'Actividad', 'Zona', 'Aciertos', 'Preguntas', 'Nota', 'Fallos', 'Id', 'Asignatura', 'Usuario', 'Código usuario'],
  'Progreso': ['Tema', 'Actividad', 'Pieza', 'Ahora', 'Veces fallada', 'Última vez', 'Código', 'Marca', 'Usuario', 'Código usuario'],
  'Juegos': ['Fecha', 'De', 'Para', 'Tema', 'Palabras', 'Estado', 'Puntos', 'Id', 'Datos', 'Marca'],
  'Palabras': ['Tema', 'Palabra', 'Significado (sale como pista)', 'Aviso'],
  'Usuarios': ['Nombre', 'Código', 'Clave'],
  'Agenda': ['Tipo', 'Texto', 'Fecha', 'Hecho', 'Id', 'Huella', 'Marca']
};

// Primeras palabras del juego. Solo se usan al crear la pestaña «Palabras»: después se cambian allí o desde la app
var INICIO = [
  ["Naturaleza", "ALBA", "Primera luz del día, antes de salir el sol."],
  ["Naturaleza", "OCASO", "Momento en que se pone el sol."],
  ["Naturaleza", "BRISA", "Viento suave, sobre todo el que viene del mar."],
  ["Naturaleza", "ARROYO", "Río pequeño, con poca agua."],
  ["Naturaleza", "CAUCE", "Lugar por donde corre el agua de un río."],
  ["Naturaleza", "CUMBRE", "Parte más alta de una montaña."],
  ["Naturaleza", "LADERA", "Cada lado inclinado de una montaña."],
  ["Naturaleza", "GRUTA", "Cueva entre rocas."],
  ["Naturaleza", "SAVIA", "Líquido que circula por dentro de las plantas y las alimenta."],
  ["Naturaleza", "GUARIDA", "Lugar donde se refugian los animales salvajes."],
  ["Naturaleza", "ESCARCHA", "Capa fina de hielo que se forma de noche sobre las plantas y el suelo."],
  ["Naturaleza", "VENDAVAL", "Viento muy fuerte."],
  ["Naturaleza", "DUNA", "Colina de arena que forma el viento."],
  ["Cómo es una persona", "AUDAZ", "Que se atreve a hacer cosas difíciles o peligrosas."],
  ["Cómo es una persona", "HUMILDE", "Que no presume de lo que sabe ni de lo que tiene."],
  ["Cómo es una persona", "TENAZ", "Que no se rinde hasta conseguir lo que quiere."],
  ["Cómo es una persona", "ASTUTO", "Hábil para conseguir algo o para que no lo engañen."],
  ["Cómo es una persona", "HURAÑO", "Que evita estar con otras personas."],
  ["Cómo es una persona", "TACAÑO", "Que no quiere gastar ni compartir lo que tiene."],
  ["Cómo es una persona", "CAUTO", "Que actúa con cuidado para evitar peligros."],
  ["Cómo es una persona", "SINCERO", "Que dice lo que piensa de verdad, sin mentir."],
  ["Cómo es una persona", "INGENUO", "Que se lo cree todo porque no piensa que quieran engañarlo."],
  ["Cómo es una persona", "TERCO", "Que no cambia de idea aunque le den buenas razones."],
  ["Cómo es una persona", "AFABLE", "Amable y agradable con los demás."],
  ["Cómo es una persona", "ALTIVO", "Que se cree mejor que los demás."],
  ["Palabras curiosas", "ENIGMA", "Cosa misteriosa y difícil de entender o de adivinar."],
  ["Palabras curiosas", "HAZAÑA", "Acción importante y muy valiente."],
  ["Palabras curiosas", "ATAJO", "Camino más corto para llegar a un sitio."],
  ["Palabras curiosas", "BULLICIO", "Ruido que hace mucha gente junta."],
  ["Palabras curiosas", "DESVÁN", "Parte más alta de una casa, bajo el tejado, donde se guardan cosas."],
  ["Palabras curiosas", "PENUMBRA", "Sombra débil, entre la luz y la oscuridad."],
  ["Palabras curiosas", "SOSIEGO", "Tranquilidad y calma."],
  ["Palabras curiosas", "VESTIGIO", "Resto o señal que queda de algo del pasado."],
  ["Palabras curiosas", "ALIADO", "Persona o país que se une a otro para ayudarse."],
  ["Palabras curiosas", "TRAVESÍA", "Viaje largo, sobre todo por mar."],
  ["Palabras curiosas", "ANTIFAZ", "Máscara que tapa la cara alrededor de los ojos."],
  ["Palabras curiosas", "AMULETO", "Objeto que alguien lleva porque cree que le da suerte."],
  ["Palabras curiosas", "PÓCIMA", "Bebida preparada con hierbas o, en los cuentos, con magia."],
  ["Palabras curiosas", "ÁNFORA", "Vasija alta de dos asas que usaban los griegos y los romanos."]
];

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
  if (n === 'Juegos') { s.getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm'); s.setColumnWidth(5, 320); s.hideColumns(8, 3); }
  if (n === 'Palabras') { s.getRange('A2:C').setNumberFormat('@'); s.getRange(2, 1, INICIO.length, 3).setValues(INICIO); s.setColumnWidth(1, 170); s.setColumnWidth(3, 460); s.setColumnWidth(4, 260); }
  if (n === 'Agenda') { s.getRange('B2:B').setNumberFormat('@'); s.getRange('C2:C').setNumberFormat('dd/mm/yyyy'); s.setColumnWidth(2, 320); s.hideColumns(5, 3); }
  return s;
}

function preparar() {
  var h = SpreadsheetApp.getActive();
  hoja(h, 'Agenda'); hoja(h, 'Usuarios'); hoja(h, 'Juegos'); hoja(h, 'Palabras');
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
  return { ok: true, est: out, ex: ex, his: rondas(u), ad: ad, yo: { u: u, n: nom[u], ad: ad ? 1 : 0 }, otros: otros, not: agenda(h, p.not || [], ahora, ad), jue: juegos(h, p.jue || [], ahora, u, nom), pal: palabras(h, ad ? p.pal || [] : []),
    gente: Object.keys(nom).filter(function (w) { return w !== u; }).map(function (w) { return { u: w, n: nom[w] }; }) };
}

// Lista de palabras del juego: se escribe en la pestaña «Palabras» o desde la app con el usuario adulto. Temas de 4 palabras o más
function palabras(h, cambios) {
  var s = hoja(h, 'Palabras'), leer = function () { var n = s.getLastRow() - 1; return n > 0 ? s.getRange(2, 1, n, 4).getValues() : []; };
  var lim = function (v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n); };
  cambios.slice(0, 100).forEach(function (c) {
    var w = lim(c.w, 20).toUpperCase(), i = -1, l = leer();
    l.forEach(function (f, j) { if (lim(f[1], 20).toUpperCase() === w) i = j; });
    if (c.del) { if (i >= 0) s.getRange(i + 2, 1, 1, 4).clearContent(); return; }
    if (!/^[A-ZÁÉÍÓÚÜÑ]{4,8}$/.test(w) || !lim(c.tm, 24)) return;
    if (i < 0) { for (i = 0; i < l.length && lim(l[i][1], 20); i++); }
    s.getRange(i + 2, 1, 1, 4).setValues([[txt(lim(c.tm, 24)), w, txt(lim(c.s, 160), 160), '']]);
  });
  var out = [], ya = {};
  leer().forEach(function (f, j) {
    var t = lim(f[0], 24), w = lim(f[1], 20).toUpperCase(), a = '';
    if (!w) return;
    if (!/^[A-ZÁÉÍÓÚÜÑ]{4,8}$/.test(w)) a = 'No sale: debe tener de 4 a 8 letras, sin espacios';
    else if (!/^[A-Za-zÁÉÍÓÚÜÑáéíóúüñ ]{2,24}$/.test(t)) a = 'No sale: falta el tema, o lleva signos o números';
    else if (ya[w]) a = 'Repetida'; else { ya[w] = 1; out.push([t, w, lim(f[2], 160)]); }
    if (String(f[3] || '') !== a) s.getRange(j + 2, 4, 1, 1).setValues([[a]]);
  });
  return out.slice(0, 800);
}

// Hundir la palabra: quien esconde las palabras crea el reto y solo quien lo recibe puede jugarlo
function juegos(h, cambios, ahora, u, nom) {
  var s = hoja(h, 'Juegos'), n = s.getLastRow() - 1, l = [], pos = {};
  (n > 0 ? s.getRange(2, 1, n, 10).getValues() : []).forEach(function (f, i) { var o = null; try { o = JSON.parse(f[8]); } catch (e) {} l.push(o); if (o) pos[o.i] = i; });
  var ent = function (v, m) { v = Math.floor(Number(v)); return v >= 0 && v <= m ? v : 0; };
  cambios.slice(0, 40).forEach(function (c) {
    var i = String(c.i || ''), t = Math.min(Number(c.t) || 1, ahora), q = pos[i], o;
    if (!/^j[a-z0-9]{3,30}$/.test(i)) return;
    if (q === undefined) {
      if (c.de !== u || c.a === u || !nom[c.a] || !/^[A-Za-zÁÉÍÓÚÜÑáéíóúüñ ]{2,24}$/.test(c.tm)) return;
      var w = (Array.isArray(c.w) ? c.w : []).slice(0, 6).filter(function (x) { return Array.isArray(x) && /^[A-ZÁÉÍÓÚÜÑ]{3,8}$/.test(x[0]); }).map(function (x) { return [x[0], ent(x[1], 7), ent(x[2], 7), x[3] ? 1 : 0, String(x[4] || '').slice(0, 160)]; });
      if (!w.length) return;
      o = { i: i, de: u, a: c.a, tm: c.tm, w: w, f: [], r: {}, fin: 0, c: t, t: t };
      q = pos[i] = l.length; l.push(o);
    } else {
      o = l[q];
      if (o.a !== u || o.fin || o.t >= t) return;
      var v = {}; o.f = (Array.isArray(c.f) ? c.f : []).slice(0, 64).map(function (x) { return ent(x, 63); }).filter(function (x) { return v[x] ? false : (v[x] = 1); });
      o.r = {};
      o.w.forEach(function (_, k) { var e = c.r && c.r[k]; if (e) { o.r[k] = { l: (Array.isArray(e.l) ? e.l : []).slice(0, 8).map(function (x) { return ent(x, 7); }), n: ent(e.n, 9) }; if (e.ok === 0 || e.ok === 1) { o.r[k].ok = e.ok; o.r[k].p = ent(e.p, 10); } } });
      o.fin = c.fin ? Math.min(Number(c.fin) || ahora, ahora) : 0; o.pt = ent(c.pt, 70); o.t = t;
    }
    s.getRange(q + 2, 1, 1, 10).setValues([[new Date(o.c), nom[o.de] || o.de, nom[o.a] || o.a, o.tm, o.w.map(function (x) { return x[0]; }).join(', '), o.fin ? 'Terminado' : o.f.length ? 'Jugando' : 'Por jugar', o.fin ? o.pt : '', o.i, JSON.stringify(o), o.t]]);
  });
  return l.filter(function (o) { return o && (o.de === u || o.a === u); }).slice(-60);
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
