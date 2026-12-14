/**
 * CUADERNO DE CLASE - App para iPhone (Apps Script)
 * Lee y escribe en los 5 cuadernos de Google Sheets.
 *
 * En cada cuaderno:
 *   Actividades: fila 2 evaluación ("1-Eval."), fila 3 actividad, fila 4 UD, fila 5 fecha (la escribe la app al crear),
 *                fila 6 tipo (AE1/AE2/AE3). Alumnos en la columna A desde la fila 7.
 *                Tabla de observaciones: cabecera "FECHA" en la columna A (fila 45 ahora; la app la busca sola).
 *   Parametros:  desde la fila 4 -> A: Nº UD, B: evaluación ("1-Eval."), C: nombre de la UD.
 *   Ev. Continua: la app lee la columna cuyo título es "NOTA CONTINUA CRITERIOS".
 *
 * Para añadir o cambiar un grupo, edita solo la lista GRUPOS.
 */
const GRUPOS = [
  { nombre: 'CYR-1D',  id: '1Ws5dKsoxr1dzNG3E06kKQ2Yylc6mTqwTgsKp0hbNBCA' },
  { nombre: 'CYR-3CD', id: '1feoOgqepHiziGnA_EvX3zddwGGfarg0aX9Tj-Kh1e4o' },
  { nombre: 'TEC-4A',  id: '1iaRQ2XRahemXAe_srwFNVwiBAZWdwgjAtVL48OY9FV4' },
  { nombre: 'DIGI-4A', id: '1CoUDSp7MailSGOPiGWp_UHjWjAtCYNVLNSQgdc91hjg' },
  { nombre: 'TECI-1A', id: '1zZpwim29vBh-wBJufQPy2SA8AJBOVq0JZy_WpYPvT0U' },
  // Cuaderno de PRUEBAS (copia de TECI-1A con alumnado inventado): para probar cambios de la app sin tocar datos reales.
  // Para quitarlo de la portada, borra esta línea.
  { nombre: 'PRUEBAS', id: '16FdiV9hqsX8i219mK4jShZp8Sov_A-u3x60Vj8BtSJs' }
];

const H_ACT = 'Actividades';
const H_PAR = 'Parametros';
const H_EC  = 'Ev. Continua';
const F_EVAL = 2, F_NOMBRE = 3, F_UD = 4, F_FECHA = 5, F_AE = 6, F_ALUM = 7;
const COL_ACT = 3;               // primera columna de actividades (C)
const AES = ['AE1', 'AE2', 'AE3'];
const MARCA_GRUPO = '★ GRUPO';   // en la columna ALUMNO/A de la tabla de observaciones: entrada del diario de clase
const N_OBS = 8;                 // FECHA, CLASE, ALUMNO/A, UD., ACTIVIDAD, COMENTARIO, POSITIVOS, NEGATIVOS

/**
 * Icono (favicon) de la app: dirección PÚBLICA de una imagen cuadrada PNG, por ejemplo tu foto subida a Drive
 * y compartida como "Cualquier persona con el enlace":
 *   'https://drive.google.com/uc?export=download&id=ID_DE_TU_ARCHIVO&format=png'
 * Déjalo vacío ('') para no usar icono. Si la dirección no es válida, la app se abre igual (sin icono).
 * Ojo: el iPhone puede no usar este icono al "Añadir a pantalla de inicio" (no está garantizado).
 */
const ICONO_URL = '';

function doGet() {
  const out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Cuaderno iFraneca')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  if (ICONO_URL) {
    try { out.setFaviconUrl(ICONO_URL); } catch (e) { /* dirección no válida: se ignora */ }
  }
  return out;
}

/* ---------------- utilidades ---------------- */

function s_(x) { return x === null || x === undefined ? '' : String(x).trim(); }
function norm_(x) { return s_(x).replace(/\s+/g, ' ').toUpperCase(); }

function libro_(nombre) {
  const g = GRUPOS.filter(function (x) { return x.nombre === nombre; })[0];
  if (!g) throw new Error('Grupo desconocido: ' + nombre);
  return SpreadsheetApp.openById(g.id);
}

function hoja_(ss, nombre) {
  const h = ss.getSheetByName(nombre);
  if (!h) throw new Error('No existe la pestaña "' + nombre + '"');
  return h;
}

/** Fila de la cabecera de observaciones (celda "FECHA" en la columna A, por debajo de los alumnos). */
function filaLog_(sh) {
  const n = Math.max(sh.getLastRow(), F_ALUM);
  const a = sh.getRange(1, 1, n, 1).getValues();
  for (let r = F_ALUM; r <= n; r++) {
    if (norm_(a[r - 1][0]) === 'FECHA') return r;
  }
  throw new Error('No encuentro la tabla de observaciones (celda "FECHA" en la columna A de Actividades)');
}

function valor_(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (typeof v === 'number') return v;
  return s_(v);
}

/** Fecha de la celda como "d/M/yyyy" (como se ve en la hoja); si es texto, tal cual. */
function fechaTxt_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'd/M/yyyy');
  return s_(v);
}

/** "yyyy-MM-dd" -> Date (medianoche en la zona de la hoja). Si no es válida: hoy (si porDefecto) o null. */
function fechaDe_(ss, txt, porDefecto) {
  const tz = ss.getSpreadsheetTimeZone();
  let f = null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s_(txt))) {
    try { f = Utilities.parseDate(s_(txt), tz, 'yyyy-MM-dd'); } catch (e) { f = null; }
  }
  if (!f && porDefecto) f = Utilities.parseDate(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), tz, 'yyyy-MM-dd');
  return f;
}

function limpiarNombre_(x) {
  const t = s_(x).replace(/\s+/g, ' ').replace(/^[=+\-@]+/, '').trim();
  if (!t) throw new Error('El nombre está vacío');
  if (t.length > 80) throw new Error('El nombre es demasiado largo (máximo 80 caracteres)');
  return t;
}

/** Mapa nombre de alumno -> "NOTA CONTINUA CRITERIOS" (texto tal como se ve en la hoja). */
function leerContinua_(ss) {
  const sh = ss.getSheetByName(H_EC);
  if (!sh) return {};
  const lr = sh.getLastRow(), lc = sh.getLastColumn();
  const out = {};
  if (lr < 1 || lc < 1) return out;
  // Solo se lee la cabecera (4 filas) y después dos columnas: nombres y nota continua
  const cab = sh.getRange(1, 1, Math.min(4, lr), lc).getDisplayValues();
  let fila = -1, col = -1;
  for (let r = 0; r < cab.length && col < 0; r++) {
    for (let c = 0; c < cab[r].length; c++) {
      if (norm_(cab[r][c]) === 'NOTA CONTINUA CRITERIOS') { fila = r; col = c; break; }
    }
  }
  if (col < 0 || lr <= fila + 1) return out;
  const n = lr - fila - 1;
  const nombres = sh.getRange(fila + 2, 1, n, 1).getDisplayValues();
  const notas = sh.getRange(fila + 2, col + 1, n, 1).getDisplayValues();
  for (let i = 0; i < n; i++) {
    const nom = s_(nombres[i][0]);
    if (nom) out[nom] = s_(notas[i][0]);
  }
  return out;
}

/**
 * Nota de cada evaluación por separado: pestañas "1 EVAL", "2 EVAL", "3 EVAL" (la última columna titulada "NOTA").
 * Devuelve { '1-Eval.': {nombre: nota}, ... }. Si la pestaña de una evaluación aún no existe, queda vacía.
 */
function leerNotasEval_(ss, evs) {
  const out = {};
  const hojas = ss.getSheets();
  evs.forEach(function (ev) {
    const m = {};
    out[ev] = m;
    const n = parseInt(ev, 10);
    if (isNaN(n)) return;
    const re = new RegExp('^\\s*' + n + '\\s*[ºª°]?\\s*EVAL', 'i');
    const sh = hojas.filter(function (h) { return re.test(h.getName()); })[0];
    if (!sh) return;
    const lr = sh.getLastRow(), lc = sh.getLastColumn();
    if (lr < 2 || lc < 1) return;
    const cab = sh.getRange(1, 1, Math.min(8, lr), lc).getDisplayValues();
    let fila = -1, col = -1;
    for (let r = 0; r < cab.length; r++) {
      for (let c = 0; c < cab[r].length; c++) {
        if (norm_(cab[r][c]) === 'NOTA' && c >= col) { fila = r; col = c; }   // la columna NOTA situada más a la derecha
      }
    }
    if (col < 0 || lr <= fila + 1) return;
    const k = lr - fila - 1;
    const nombres = sh.getRange(fila + 2, 1, k, 1).getDisplayValues();
    const notas = sh.getRange(fila + 2, col + 1, k, 1).getDisplayValues();
    for (let i = 0; i < k; i++) {
      const nom = s_(nombres[i][0]);
      if (nom) m[nom] = s_(notas[i][0]);
    }
  });
  return out;
}

/**
 * Nota puesta en Séneca de cada evaluación, en "Ev. Continua": la columna a la derecha de la cabecera
 * "NOTA CONTINUA n-EVAL" (la gris, redondeada). "NOTA CONTINUA ORDINARIA" cuenta como 3ª si no hay "3-EVAL".
 * Devuelve { '1': {nombre: nota}, '2': {...}, ... }.
 */
function leerSeneca_(ss) {
  const sh = ss.getSheetByName(H_EC);
  const out = {};
  if (!sh) return out;
  const lr = sh.getLastRow(), lc = sh.getLastColumn();
  if (lr < 2 || lc < 2) return out;
  const cab = sh.getRange(1, 1, Math.min(4, lr), lc).getDisplayValues();
  const cols = {};
  let filaCab = -1, colOrd = -1;
  for (let r = 0; r < cab.length; r++) {
    for (let c = 0; c < cab[r].length - 1; c++) {
      const t = norm_(cab[r][c]);
      let m = t.match(/^NOTA ?CONTINUA ?(\d)\s*-?\s*EVAL/);
      if (m) { cols[m[1]] = c + 1; filaCab = Math.max(filaCab, r); }
      else if (/^NOTA ?CONTINUA ?ORDINARIA/.test(t)) { colOrd = c + 1; filaCab = Math.max(filaCab, r); }
    }
  }
  if (colOrd >= 0 && !cols['3']) cols['3'] = colOrd;
  const evs = Object.keys(cols);
  if (!evs.length) return out;
  // los alumnos empiezan en la primera fila con datos tras la fila de códigos de criterios (cabecera + 1)
  const ini = filaCab + 2;   // índice 0-based de la primera fila de alumnos
  if (lr <= ini) return out;
  const n = lr - ini;
  const datos = sh.getRange(ini + 1, 1, n, lc).getDisplayValues();
  evs.forEach(function (ev) {
    const m = {};
    out[ev] = m;
    for (let i = 0; i < n; i++) {
      const nom = s_(datos[i][0]);
      if (nom) m[nom] = s_(datos[i][cols[ev]]);
    }
  });
  return out;
}

/* ---------------- lectura ---------------- */

/** Dirección de la app web (la guarda el cliente para poder reabrirla si caduca la sesión de Google). */
function getUrlApp() {
  return ScriptApp.getService().getUrl();
}

function getGrupos() {
  return GRUPOS.map(function (g) { return g.nombre; });
}

function getDatosGrupo(nombre) {
  const ss = libro_(nombre);
  const sh = hoja_(ss, H_ACT);
  const logRow = filaLog_(sh);
  const lastCol = Math.max(sh.getLastColumn(), COL_ACT);
  const nAl = logRow - F_ALUM;
  const tz = ss.getSpreadsheetTimeZone();

  const cab = sh.getRange(1, 1, F_AE, lastCol).getValues();
  const vals = nAl > 0 ? sh.getRange(F_ALUM, 1, nAl, lastCol).getValues() : [];
  const forms = nAl > 0 ? sh.getRange(F_ALUM, 1, nAl, lastCol).getFormulas() : [];

  // Alumnos
  const alumnos = [];
  for (let i = 0; i < vals.length; i++) {
    const n = s_(vals[i][0]);
    if (n && n !== '-') alumnos.push({ nombre: n, fila: F_ALUM + i, i: i });
  }

  // Actividades (columnas con nombre en la fila 3)
  const acts = [];
  for (let c = COL_ACT - 1; c < lastCol; c++) {
    const nom = s_(cab[F_NOMBRE - 1][c]);
    if (!nom) continue;
    let classroom = false;
    for (let i = 0; i < forms.length; i++) {
      if (/VOLCADO/i.test(forms[i][c])) { classroom = true; break; }
    }
    acts.push({
      col: c + 1,
      nombre: nom,
      ev: s_(cab[F_EVAL - 1][c]),
      ud: s_(cab[F_UD - 1][c]),
      fecha: fechaTxt_(cab[F_FECHA - 1][c], tz),
      ae: s_(cab[F_AE - 1][c]),
      classroom: classroom,
      notas: alumnos.map(function (a) { return valor_(vals[a.i][c]); }),
      formula: alumnos.map(function (a) { return !!forms[a.i][c]; })
    });
  }

  // UD y evaluaciones (Parametros)
  const par = hoja_(ss, H_PAR);
  const lp = par.getLastRow();
  const filasPar = lp >= 4 ? par.getRange(4, 1, lp - 3, 3).getValues() : [];
  const uds = [];
  // Solo filas con evaluación del tipo "1-Eval." (ignora otras tablas que haya más abajo en la pestaña)
  filasPar.forEach(function (r, k) {
    if (s_(r[2]) && /^\d+-Eval\.?$/i.test(s_(r[1]))) uds.push({ n: s_(r[0]), ev: s_(r[1]), nombre: String(r[2]), fila: 4 + k });
  });
  const evs = [];
  uds.forEach(function (u) { if (evs.indexOf(u.ev) < 0) evs.push(u.ev); });
  evs.sort(function (a, b) { return (parseInt(a, 10) || 99) - (parseInt(b, 10) || 99); });

  // Nota continua (criterios, desde el principio de curso) y nota de cada evaluación por separado
  const cont = leerContinua_(ss);
  const notaEvMap = leerNotasEval_(ss, evs);
  const senecaMap = leerSeneca_(ss);

  // Evaluación de cada observación: columna I (EVAL.) si existe; si no, se deduce de la actividad o de la UD
  const evDeAct = {}, evDeUd = {};
  acts.forEach(function (a) { if (!(a.nombre in evDeAct)) evDeAct[a.nombre] = a.ev; });
  uds.forEach(function (u) { if (!(s_(u.nombre) in evDeUd)) evDeUd[s_(u.nombre)] = u.ev; });

  // Totales de positivos/negativos y lista de observaciones por alumno (en el orden de la tabla)
  const pos = {}, neg = {}, obs = {}, diario = [];
  const lr = sh.getLastRow();
  if (lr > logRow) {
    sh.getRange(logRow + 1, 1, lr - logRow, N_OBS + 1).getValues().forEach(function (r, k) {
      const a = s_(r[2]);
      if (!a) return;
      if (a === MARCA_GRUPO) {          // diario de clase (no es de ningún alumno)
        const f = r[0] instanceof Date ? r[0] : null;
        diario.push({
          fila: logRow + 1 + k,
          fecha: f ? Utilities.formatDate(f, tz, 'dd/MM/yyyy') : s_(r[0]),
          iso: f ? Utilities.formatDate(f, tz, 'yyyy-MM-dd') : '',
          ev: s_(r[8]) || evDeAct[s_(r[4])] || evDeUd[s_(r[3])] || '',
          ud: s_(r[3]), act: s_(r[4]), texto: s_(r[5])
        });
        return;
      }
      const p = Number(r[6]) || 0, n = Number(r[7]) || 0;
      pos[a] = (pos[a] || 0) + p;
      neg[a] = (neg[a] || 0) + n;
      const act = s_(r[4]), ud = s_(r[3]);
      (obs[a] = obs[a] || []).push({
        fecha: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy') : s_(r[0]),
        ev: s_(r[8]) || evDeAct[act] || evDeUd[ud] || '',
        act: act,
        texto: s_(r[5]),
        pos: p,
        neg: n
      });
    });
  }

  return {
    grupo: nombre,
    alumnos: alumnos.map(function (a) { return { nombre: a.nombre, fila: a.fila }; }),
    acts: acts,
    uds: uds,
    evs: evs,
    continua: alumnos.map(function (a) { return cont[a.nombre] || ''; }),
    notaEv: evs.reduce(function (o, ev) {
      o[ev] = alumnos.map(function (a) { return notaEvMap[ev][a.nombre] || ''; });
      return o;
    }, {}),
    seneca: evs.reduce(function (o, ev) {
      const m = senecaMap[String(parseInt(ev, 10))] || {};
      o[ev] = alumnos.map(function (a) { return m[a.nombre] || ''; });
      return o;
    }, {}),
    pos: alumnos.map(function (a) { return pos[a.nombre] || 0; }),
    neg: alumnos.map(function (a) { return neg[a.nombre] || 0; }),
    // observaciones de cada alumno, de la más reciente a la más antigua
    obs: alumnos.map(function (a) { return (obs[a.nombre] || []).slice().reverse(); }),
    diario: diario
  };
}

/* ---------------- escritura ---------------- */

/**
 * Crea una actividad en la primera columna libre (fila 3 vacía).
 * fecha: "yyyy-MM-dd" (si viene vacía o mal formada, se usa hoy). Se escribe en la fila 5.
 */
function crearActividad(grupo, ev, ud, nombre, ae, fecha) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = libro_(grupo);
    const sh = hoja_(ss, H_ACT);
    const nom = limpiarNombre_(nombre);
    if (AES.indexOf(ae) < 0) throw new Error('Tipo de actividad no válido');
    if (!s_(ev)) throw new Error('Falta la evaluación');
    if (!s_(ud)) throw new Error('Falta la UD');

    const logRow = filaLog_(sh);
    const maxCol = sh.getMaxColumns();
    const cab = sh.getRange(1, 1, F_AE, maxCol).getValues();

    for (let c = COL_ACT - 1; c < maxCol; c++) {
      if (s_(cab[F_NOMBRE - 1][c]).toLowerCase() === nom.toLowerCase() &&
          s_(cab[F_EVAL - 1][c]) === s_(ev)) {
        return { estado: 'duplicada' };
      }
    }

    let col = -1;
    for (let c = COL_ACT - 1; c < maxCol; c++) {
      if (!s_(cab[F_NOMBRE - 1][c])) { col = c + 1; break; }
    }
    if (col < 0) {
      sh.insertColumnAfter(maxCol);
      col = maxCol + 1;
    }

    sh.getRange(F_EVAL, col).setValue(ev);
    sh.getRange(F_NOMBRE, col).setValue(nom);
    sh.getRange(F_UD, col).setValue(ud);
    sh.getRange(F_AE, col).setValue(ae);

    // Fecha de la actividad (fila 5): la indicada o, si no, hoy, en la zona horaria de la hoja
    sh.getRange(F_FECHA, col).setValue(fechaDe_(ss, fecha, true)).setNumberFormat('d/M/yyyy');

    // Quita las fórmulas de Classroom que hubiera en las celdas de alumnos de esa columna
    const nAl = logRow - F_ALUM;
    if (nAl > 0) {
      const rg = sh.getRange(F_ALUM, col, nAl, 1);
      const f = rg.getFormulas();
      if (f.some(function (x) { return x[0]; })) {
        const v = rg.getValues();
        rg.setValues(v.map(function (x, i) { return [f[i][0] ? '' : x[0]]; }));
      }
    }
    SpreadsheetApp.flush();
    return { estado: 'ok', col: col, nombre: nom };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Guarda nota y/u observación.
 * p = {col, actividad, fila, alumno, ud, nota ('' si no hay), comentario, pos, neg}
 */
function guardar(grupo, p, sobrescribir) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = libro_(grupo);
    const sh = hoja_(ss, H_ACT);

    if (s_(sh.getRange(p.fila, 1).getValue()) !== s_(p.alumno)) {
      throw new Error('La lista de alumnos ha cambiado. Vuelve a abrir el grupo.');
    }

    // Nota
    let antes = null, obsFila = 0;
    if (p.nota !== '' && p.nota !== null && p.nota !== undefined) {
      const nota = Number(p.nota);
      if (isNaN(nota) || nota < 0 || nota > 10) throw new Error('Nota no válida');
      if (!p.col) throw new Error('Falta la actividad');
      if (s_(sh.getRange(F_NOMBRE, p.col).getValue()) !== s_(p.actividad)) {
        throw new Error('La actividad ha cambiado de columna. Vuelve a abrir el grupo.');
      }
      const celda = sh.getRange(p.fila, p.col);
      const actual = celda.getValue();
      if (!sobrescribir && actual !== '' && actual !== null) {
        return { estado: 'existe', actual: actual };
      }
      antes = { valor: actual === null ? '' : actual, formula: celda.getFormula() };   // para poder deshacer
      celda.setValue(nota);
    }

    // Observación (comentario / positivos / negativos)
    const pos = Math.max(0, Math.floor(Number(p.pos) || 0));
    const neg = Math.max(0, Math.floor(Number(p.neg) || 0));
    const com = s_(p.comentario);
    if (com || pos || neg) {
      const fila = filaObsLibre_(sh);
      sh.getRange(fila, 1, 1, N_OBS + 1).setValues([[
        new Date(), grupo, s_(p.alumno), s_(p.ud), s_(p.actividad),
        com.replace(/^[=+\-@]+/, ''), pos || '', neg || '', s_(p.ev)
      ]]);
      sh.getRange(fila, 1).setNumberFormat('dd/MM/yyyy');
      obsFila = fila;
    }

    SpreadsheetApp.flush();
    return { estado: 'ok', continua: leerContinua_(ss)[s_(p.alumno)] || '', antes: antes, obsFila: obsFila };
  } finally {
    lock.releaseLock();
  }
}

/** Primera fila vacía de la tabla de observaciones (crea la fila y la cabecera EVAL. si hace falta). */
function filaObsLibre_(sh) {
  const logRow = filaLog_(sh);
  const maxRow = sh.getMaxRows();
  const ult = sh.getLastRow();
  let fila = -1;
  if (ult > logRow) {
    const d = sh.getRange(logRow + 1, 1, ult - logRow, N_OBS).getValues();
    for (let i = 0; i < d.length; i++) {
      if (d[i].every(function (x) { return x === '' || x === null; })) { fila = logRow + 1 + i; break; }
    }
  }
  if (fila < 0) fila = Math.max(ult, logRow) + 1;
  if (fila > maxRow) sh.insertRowsAfter(maxRow, fila - maxRow);
  if (sh.getMaxColumns() < N_OBS + 1) sh.insertColumnAfter(sh.getMaxColumns());
  if (!s_(sh.getRange(logRow, N_OBS + 1).getValue())) sh.getRange(logRow, N_OBS + 1).setValue('EVAL.');
  return fila;
}

/* ---------------- deshacer / editar / comprobar ---------------- */

/**
 * Deshace un guardado de la app. Solo toca lo que la propia app escribió y solo si no ha cambiado desde entonces.
 * d = {fila, col, alumno, actividad, nota, antes:{valor, formula}, obsFila, comentario, pos, neg}
 */
function deshacer(grupo, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = libro_(grupo);
    const sh = hoja_(ss, H_ACT);
    const res = { nota: 'no', obs: 'no' };

    if (d.nota !== '' && d.nota !== null && d.nota !== undefined && d.col) {
      const mismoAlumno = s_(sh.getRange(d.fila, 1).getValue()) === s_(d.alumno);
      const mismaAct = s_(sh.getRange(F_NOMBRE, d.col).getValue()) === s_(d.actividad);
      const celda = sh.getRange(d.fila, d.col);
      if (mismoAlumno && mismaAct && !celda.getFormula() && Number(celda.getValue()) === Number(d.nota)) {
        const a = d.antes || {};
        if (a.formula) celda.setFormula(a.formula);
        else celda.setValue(a.valor === undefined || a.valor === null ? '' : a.valor);
        res.nota = 'ok';
      } else {
        res.nota = 'cambiada';
      }
    }

    if (d.obsFila) {
      const f = Number(d.obsFila);
      const logRow = filaLog_(sh);
      if (f > logRow && f <= sh.getMaxRows()) {
        const r = sh.getRange(f, 1, 1, N_OBS + 1).getValues()[0];
        const com = s_(d.comentario).replace(/^[=+\-@]+/, '');
        if (s_(r[2]) === s_(d.alumno) && s_(r[5]) === com &&
            (Number(r[6]) || 0) === (Number(d.pos) || 0) && (Number(r[7]) || 0) === (Number(d.neg) || 0)) {
          sh.getRange(f, 1, 1, N_OBS + 1).clearContent();
          res.obs = 'ok';
        } else {
          res.obs = 'cambiada';
        }
      } else {
        res.obs = 'cambiada';
      }
    }

    SpreadsheetApp.flush();
    return { estado: 'ok', res: res, continua: leerContinua_(ss)[s_(d.alumno)] || '' };
  } finally {
    lock.releaseLock();
  }
}

/** Cambia evaluación, UD, tipo y/o fecha de una actividad existente (el nombre no se cambia). */
function editarActividad(grupo, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = libro_(grupo);
    const sh = hoja_(ss, H_ACT);
    const col = Number(d.col);
    const maxCol = sh.getMaxColumns();
    if (!col || col < COL_ACT || col > maxCol) throw new Error('Actividad no válida');
    if (AES.indexOf(d.ae) < 0) throw new Error('Tipo de actividad no válido');
    if (!s_(d.ev)) throw new Error('Falta la evaluación');
    if (!s_(d.ud)) throw new Error('Falta la UD');
    if (s_(sh.getRange(F_NOMBRE, col).getValue()) !== s_(d.nombre)) {
      throw new Error('La actividad ha cambiado de columna. Vuelve a abrir el grupo.');
    }
    const cab = sh.getRange(1, 1, F_AE, maxCol).getValues();
    for (let c = COL_ACT - 1; c < maxCol; c++) {
      if (c + 1 !== col && s_(cab[F_NOMBRE - 1][c]).toLowerCase() === s_(d.nombre).toLowerCase() &&
          s_(cab[F_EVAL - 1][c]) === s_(d.ev)) {
        return { estado: 'duplicada' };
      }
    }
    sh.getRange(F_EVAL, col).setValue(d.ev);
    sh.getRange(F_UD, col).setValue(d.ud);
    sh.getRange(F_AE, col).setValue(d.ae);
    const f = fechaDe_(ss, d.fecha, false);        // sin fecha válida: se deja la que hubiera
    if (f) sh.getRange(F_FECHA, col).setValue(f).setNumberFormat('d/M/yyyy');
    SpreadsheetApp.flush();
    return { estado: 'ok' };
  } finally {
    lock.releaseLock();
  }
}

/** Revisa la estructura de cada cuaderno y devuelve los avisos de cada uno. */
function comprobar() {
  return GRUPOS.map(function (g) {
    const r = { grupo: g.nombre, avisos: [], alumnos: 0, actividades: 0 };
    try {
      const ss = SpreadsheetApp.openById(g.id);
      const sh = ss.getSheetByName(H_ACT);
      if (!sh) {
        r.avisos.push('Falta la pestaña "' + H_ACT + '"');
      } else {
        let logRow = -1;
        try { logRow = filaLog_(sh); } catch (e) { r.avisos.push('No encuentro la celda "FECHA" (tabla de observaciones) en la columna A'); }
        const lastCol = Math.max(sh.getLastColumn(), COL_ACT);
        const cab = sh.getRange(1, 1, F_AE, lastCol).getValues();
        let sinUD = 0, sinAE = 0, sinEv = 0;
        for (let c = COL_ACT - 1; c < lastCol; c++) {
          if (!s_(cab[F_NOMBRE - 1][c])) continue;
          r.actividades++;
          if (!s_(cab[F_UD - 1][c])) sinUD++;
          if (AES.indexOf(s_(cab[F_AE - 1][c])) < 0) sinAE++;
          if (!/^\d+-Eval\.?$/i.test(s_(cab[F_EVAL - 1][c]))) sinEv++;
        }
        if (sinUD) r.avisos.push(sinUD + ' actividad(es) sin UD (la app las ignora)');
        if (sinAE) r.avisos.push(sinAE + ' actividad(es) sin tipo AE1/AE2/AE3');
        if (sinEv) r.avisos.push(sinEv + ' actividad(es) sin evaluación válida en la fila 2');
        if (logRow > 0) {
          const n = logRow - F_ALUM;
          const a = n > 0 ? sh.getRange(F_ALUM, 1, n, 1).getValues() : [];
          const vistos = {};
          a.forEach(function (x) {
            const t = s_(x[0]);
            if (!t || t === '-') return;
            r.alumnos++;
            if (vistos[t]) r.avisos.push('Alumno repetido: ' + t);
            vistos[t] = true;
          });
          if (!r.alumnos) r.avisos.push('No hay alumnos en la columna A (desde la fila ' + F_ALUM + ')');
        }
      }
      const par = ss.getSheetByName(H_PAR);
      if (!par) {
        r.avisos.push('Falta la pestaña "' + H_PAR + '"');
      } else {
        const lp = par.getLastRow();
        const fp = lp >= 4 ? par.getRange(4, 1, lp - 3, 3).getValues() : [];
        const hay = fp.some(function (x) { return s_(x[2]) && /^\d+-Eval\.?$/i.test(s_(x[1])); });
        if (!hay) r.avisos.push('En "' + H_PAR + '" no hay UD con evaluación tipo "1-Eval."');
      }
      const ec = ss.getSheetByName(H_EC);
      if (!ec) {
        r.avisos.push('Falta la pestaña "' + H_EC + '"');
      } else if (Object.keys(leerContinua_(ss)).length === 0) {
        r.avisos.push('No encuentro la columna "NOTA CONTINUA CRITERIOS" en "' + H_EC + '"');
      }
    } catch (e) {
      r.avisos.push('No se puede abrir el cuaderno: ' + (e && e.message ? e.message : e));
    }
    return r;
  });
}

/* ---------------- Unidades didácticas (pestaña Parametros) ---------------- */

/**
 * Última fila de la lista de UD: la del rango del desplegable de UD en Actividades (fila 4), p. ej. Parametros!$C$4:$C$30.
 * Así una UD nueva siempre aparece en el desplegable de la hoja y no se invaden otras tablas de más abajo.
 */
function limiteUD_(ss) {
  try {
    const dv = hoja_(ss, H_ACT).getRange(F_UD, COL_ACT).getDataValidation();
    if (dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
      const rg = dv.getCriteriaValues()[0];
      if (rg && rg.getSheet().getName() === H_PAR) return Math.min(rg.getLastRow(), hoja_(ss, H_PAR).getMaxRows());
    }
  } catch (e) {}
  return Math.min(30, hoja_(ss, H_PAR).getMaxRows());
}

function evValida_(ev) {
  const t = s_(ev);
  if (!/^\d+-Eval\.?$/i.test(t)) throw new Error('Evaluación no válida');
  return t;
}

/** Crea una UD con numeración automática en la primera fila libre (columna C vacía) de la lista. */
function crearUD(grupo, ev, nombre) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = libro_(grupo);
    const par = hoja_(ss, H_PAR);
    const nom = limpiarNombre_(nombre);
    const e = evValida_(ev);
    const lim = limiteUD_(ss);
    const v = par.getRange(4, 1, lim - 3, 3).getValues();
    let max = 0, fila = -1;
    for (let i = 0; i < v.length; i++) {
      const n = s_(v[i][2]);
      if (n) {
        if (n.toLowerCase().replace(/\s+/g, ' ') === nom.toLowerCase()) return { estado: 'duplicada' };
        const num = Number(v[i][0]);
        if (isFinite(num) && num > max) max = num;
      } else if (fila < 0) {
        fila = 4 + i;
      }
    }
    if (fila < 0) throw new Error('No queda sitio en la lista de UD de "' + H_PAR + '" (filas 4 a ' + lim + '). Amplía el rango en la hoja.');
    par.getRange(fila, 1, 1, 3).setValues([[max + 1, e, nom]]);
    SpreadsheetApp.flush();
    return { estado: 'ok', fila: fila, n: max + 1, nombre: nom };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cambia el nombre y/o la evaluación de una UD.
 * - El nombre nuevo se escribe en Parametros y en la fila 4 de todas sus actividades.
 * - La evaluación solo se puede cambiar si ninguna de sus actividades tiene notas; si se cambia,
 *   se cambia también en la fila 2 de sus actividades para que sigan contando en la evaluación correcta.
 * d = {fila, nombreAnt, nombre, ev}
 */
function editarUD(grupo, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = libro_(grupo);
    const par = hoja_(ss, H_PAR);
    const sh = hoja_(ss, H_ACT);
    const fila = Number(d.fila);
    const lim = limiteUD_(ss);
    if (!fila || fila < 4 || fila > lim) throw new Error('UD no válida');
    const nom = limpiarNombre_(d.nombre);
    const e = evValida_(d.ev);
    const actual = par.getRange(fila, 1, 1, 3).getValues()[0];
    const antes = s_(actual[2]);
    if (!antes || antes !== s_(d.nombreAnt)) throw new Error('La UD ha cambiado en la hoja. Vuelve a abrir el grupo.');
    const evAntes = s_(actual[1]);

    // Duplicados
    const v = par.getRange(4, 1, lim - 3, 3).getValues();
    for (let i = 0; i < v.length; i++) {
      if (4 + i !== fila && s_(v[i][2]).toLowerCase().replace(/\s+/g, ' ') === nom.toLowerCase()) return { estado: 'duplicada' };
    }

    // Actividades de esta UD
    const logRow = filaLog_(sh);
    const lastCol = Math.max(sh.getLastColumn(), COL_ACT);
    const cab = sh.getRange(1, 1, F_AE, lastCol).getValues();
    const nAl = logRow - F_ALUM;
    const notas = nAl > 0 ? sh.getRange(F_ALUM, 1, nAl, lastCol).getValues() : [];
    const cols = [];
    for (let c = COL_ACT - 1; c < lastCol; c++) {
      if (s_(cab[F_NOMBRE - 1][c]) && s_(cab[F_UD - 1][c]) === antes) cols.push(c);
    }
    const cambiaEv = e !== evAntes;
    if (cambiaEv) {
      const conNotas = cols.some(function (c) {
        return notas.some(function (r) { return r[c] !== '' && r[c] !== null; });
      });
      if (conNotas) return { estado: 'connotas' };
    }

    par.getRange(fila, 2, 1, 2).setValues([[e, nom]]);
    cols.forEach(function (c) {
      if (nom !== antes) sh.getRange(F_UD, c + 1).setValue(nom);
      if (cambiaEv) sh.getRange(F_EVAL, c + 1).setValue(e);
    });
    SpreadsheetApp.flush();
    return { estado: 'ok', actividades: cols.length };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- Diario de clase (observaciones del grupo) ---------------- */

/**
 * Crea, modifica o borra una entrada del diario en la tabla de observaciones (ALUMNO/A = MARCA_GRUPO).
 * d = {fila (0 = nueva), textoAnt (al modificar/borrar), fecha 'yyyy-MM-dd', ev, ud, actividad, comentario, borrar}
 */
function guardarDiario(grupo, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = libro_(grupo);
    const sh = hoja_(ss, H_ACT);
    const tz = ss.getSpreadsheetTimeZone();
    let fila = Number(d.fila) || 0;
    if (fila) {   // comprobar que la fila sigue siendo esa entrada
      const logRow = filaLog_(sh);
      if (fila <= logRow || fila > sh.getMaxRows()) throw new Error('Entrada no válida');
      const r = sh.getRange(fila, 1, 1, N_OBS + 1).getValues()[0];
      if (s_(r[2]) !== MARCA_GRUPO || s_(r[5]) !== s_(d.textoAnt)) {
        throw new Error('La entrada ha cambiado en la hoja. Vuelve a abrir el grupo.');
      }
      if (d.borrar) {
        sh.getRange(fila, 1, 1, N_OBS + 1).clearContent();
        SpreadsheetApp.flush();
        return { estado: 'ok', borrada: true };
      }
    }
    const com = s_(d.comentario).replace(/^[=+\-@]+/, '');
    if (!com) throw new Error('El comentario está vacío');
    const f = fechaDe_(ss, d.fecha, true);
    if (!fila) fila = filaObsLibre_(sh);
    sh.getRange(fila, 1, 1, N_OBS + 1).setValues([[
      f, grupo, MARCA_GRUPO, s_(d.ud), s_(d.actividad), com, '', '', s_(d.ev)
    ]]);
    sh.getRange(fila, 1).setNumberFormat('dd/MM/yyyy');
    SpreadsheetApp.flush();
    return {
      estado: 'ok',
      entrada: {
        fila: fila, fecha: Utilities.formatDate(f, tz, 'dd/MM/yyyy'), iso: Utilities.formatDate(f, tz, 'yyyy-MM-dd'),
        ev: s_(d.ev), ud: s_(d.ud), act: s_(d.actividad), texto: com
      }
    };
  } finally {
    lock.releaseLock();
  }
}
