/**
 * Dashboard del curso "IA generativa para entornos laborales" (Empoderatech, SENCE).
 * Lee la planilla "1_Participantes curso IA 100 horas" y publica los datos como JSON
 * para la página alojada en GitHub Pages (index.html).
 *
 * Las columnas se buscan por el NOMBRE del encabezado, no por la letra.
 * Así, si insertas una columna en "Curso 1", el dashboard sigue funcionando.
 */

// ====== CONFIGURACIÓN (lo único que normalmente se toca) ======
const ID_PLANILLA = 'PEGA_AQUI_EL_ID_DE_TU_PLANILLA';

const HOJA_INFO = 'Información';
const HOJA_CURSO = 'Curso 1';
const HOJA_CONEXIONES = 'Conexiones Sence';
const HOJA_ACTIVIDADES = 'Actividades';

const FILA_ENCABEZADO_CURSO = 3;      // fila de los títulos en "Curso 1"
const MODULOS_A_MOSTRAR = [1, 2, 3, 4, 5, 6];
const NOMBRES_MODULOS = [
  'Introducción a la inteligencia artificial (IA) generativa y prompt básico',
  'Comunicación y redacción profesional',
  'Investigación y análisis de información',
  'Contenido visual, sonoro y audiovisual',
  'Automatización de tareas repetitivas',
  'Taller de inteligencia artificial (IA) generativa para entornos laborales'
];
const UMBRAL_POCAS_CONEXIONES = 3;    // menos de 3 conexiones = "contactar urgente"
// ===============================================================

const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio',
  'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const MESES_CORTOS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago',
  'sep', 'oct', 'nov', 'dic'];

/** Entrega los datos como JSON. La página de GitHub Pages los lee desde esta dirección. */
function doGet() {
  let salida;
  try {
    salida = getDatos();
  } catch (e) {
    salida = { error: String(e && e.message ? e.message : e) };
  }
  return ContentService.createTextOutput(JSON.stringify(salida))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Función que llama la página. Devuelve todos los datos ya calculados. */
function getDatos() {
  const ss = SpreadsheetApp.openById(ID_PLANILLA);
  const tz = ss.getSpreadsheetTimeZone();

  const curso = leerInfo_(ss, tz);
  const base = leerCurso_(ss);
  const personas = base.personas;
  const sence = personas.filter(function (p) { return p.tipo === 'sence'; });
  const sin = personas.filter(function (p) { return p.tipo === 'sin'; });

  return {
    actualizado: Utilities.formatDate(new Date(), tz, 'dd-MM-yyyy HH:mm'),
    curso: curso,
    participantes: {
      total: sence.length + sin.length,
      sinTipo: personas.length - sence.length - sin.length,
      sence: resumenTipo_(sence),
      sin: resumenTipo_(sin)
    },
    precontrato: resumenPrecontrato_(sence),
    conexiones: resumenConexiones_(ss, sence),
    asistencia: resumenAsistencia_(base, sence, sin),
    actividades: resumenActividades_(ss, sence)
  };
}

// ---------- Información del curso ----------

function leerInfo_(ss, tz) {
  const hoja = ss.getSheetByName(HOJA_INFO);
  if (!hoja) throw new Error('No encuentro la pestaña "' + HOJA_INFO + '".');
  const filas = hoja.getDataRange().getValues();
  const info = { nombre: '', horas: '', inicio: '', termino: '', cierre: '', masterclass: [] };
  filas.forEach(function (f) {
    const clave = norm_(f[0]);
    const valor = f[1];
    if (clave === 'curso') info.nombre = String(valor).replace(/\s+/g, ' ').trim();
    else if (clave === 'cantidad de horas') info.horas = valor;
    else if (clave === 'inicio sence') info.inicio = fechaLarga_(valor, tz);
    else if (clave === 'término sence' || clave === 'termino sence') info.termino = fechaLarga_(valor, tz);
    else if (clave === 'cierre de curso') info.cierre = fechaLarga_(valor, tz);
    else if (clave === 'masterclass') info.masterclass.push(fechaCorta_(valor, tz));
  });
  return info;
}

function fechaLarga_(v, tz) {
  if (esFecha_(v)) {
    return Number(Utilities.formatDate(v, tz, 'd')) + ' de ' +
      MESES[Number(Utilities.formatDate(v, tz, 'M')) - 1] + ' de ' +
      Utilities.formatDate(v, tz, 'yyyy');
  }
  return String(v);
}

function fechaCorta_(v, tz) {
  if (esFecha_(v)) {
    return Number(Utilities.formatDate(v, tz, 'd')) + ' ' +
      MESES_CORTOS[Number(Utilities.formatDate(v, tz, 'M')) - 1];
  }
  return String(v);
}

// ---------- Hoja "Curso 1" ----------

function leerCurso_(ss) {
  const hoja = ss.getSheetByName(HOJA_CURSO);
  if (!hoja) throw new Error('No encuentro la pestaña "' + HOJA_CURSO + '".');
  const datos = hoja.getDataRange().getDisplayValues();
  const iEnc = FILA_ENCABEZADO_CURSO - 1;
  const enc = datos[iEnc].map(norm_);

  const cCorreo = enc.indexOf('correo');
  const cTipo = enc.indexOf('tipo');
  const cPre = enc.indexOf('precontrato');
  const cEstatus = cPre >= 0 ? enc.indexOf('estatus', cPre + 1) : -1;
  exigir_(cCorreo, 'Correo', HOJA_CURSO);
  exigir_(cTipo, 'Tipo', HOJA_CURSO);
  exigir_(cPre, 'Precontrato', HOJA_CURSO);
  exigir_(cEstatus, 'Estatus (a la derecha de Precontrato)', HOJA_CURSO);

  // Columnas "Clase 1", "Clase 2", ... con su fecha (fila 1 de la hoja)
  const clases = [];
  enc.forEach(function (t, i) {
    const m = /^clase (\d+)$/.exec(t);
    if (m) clases.push({ n: Number(m[1]), col: i, fecha: fechaDeClase_(datos[0][i]) });
  });

  const personas = [];
  for (let r = iEnc + 1; r < datos.length; r++) {
    const fila = datos[r];
    const correo = norm_(fila[cCorreo]);
    if (!correo) continue;
    const tipoTxt = norm_(fila[cTipo]);
    personas.push({
      correo: correo,
      tipo: tipoTxt === 'sence' ? 'sence' : (tipoTxt === 'sin sence' ? 'sin' : 'otro'),
      activo: norm_(fila[cEstatus]) === 'activo',
      precontrato: String(fila[cPre]).trim().toUpperCase(),
      asistencia: clases.map(function (c) { return String(fila[c.col]).trim().toUpperCase(); })
    });
  }
  return { personas: personas, clases: clases };
}

function fechaDeClase_(texto) {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(texto).trim());
  if (!m) return String(texto);
  return Number(m[1]) + ' ' + MESES_CORTOS[Number(m[2]) - 1];
}

function resumenTipo_(lista) {
  const activos = lista.filter(function (p) { return p.activo; }).length;
  return { inscritos: lista.length, activos: activos, desisten: lista.length - activos };
}

function resumenPrecontrato_(sence) {
  let firmado = 0, sinFirmar = 0, sinFirmarActivos = 0;
  sence.forEach(function (p) {
    if (p.precontrato === 'FIRMADO') firmado++;
    else if (p.precontrato === 'SIN FIRMAR') {
      sinFirmar++;
      if (p.activo) sinFirmarActivos++;
    }
  });
  return {
    base: sence.length,
    firmado: firmado,
    sinFirmar: sinFirmar,
    sinFirmarActivos: sinFirmarActivos,
    sinFirmarDesisten: sinFirmar - sinFirmarActivos,
    pctFirmado: porcentaje_(firmado, sence.length)
  };
}

// ---------- Conexiones SENCE (solo participantes SENCE) ----------

function resumenConexiones_(ss, sence) {
  const hoja = ss.getSheetByName(HOJA_CONEXIONES);
  if (!hoja) throw new Error('No encuentro la pestaña "' + HOJA_CONEXIONES + '".');
  const datos = hoja.getDataRange().getDisplayValues();
  const enc = datos[0].map(norm_);
  const cCorreo = enc.indexOf('correo');
  let cCon = enc.indexOf('conexiones');
  if (cCon < 0) cCon = 6; // columna G, como la usas hoy
  exigir_(cCorreo, 'Correo', HOJA_CONEXIONES);

  const porCorreo = {};
  for (let r = 1; r < datos.length; r++) {
    const correo = norm_(datos[r][cCorreo]);
    if (correo) porCorreo[correo] = Number(datos[r][cCon]) || 0;
  }

  let total = 0, conectados = 0, sinConexion = 0, pocas = 0;
  sence.forEach(function (p) {
    const n = porCorreo[p.correo] || 0;
    total += n;
    if (n === 0) sinConexion++;
    else {
      conectados++;
      if (n < UMBRAL_POCAS_CONEXIONES) pocas++;
    }
  });
  return {
    base: sence.length,
    total: total,
    conectados: conectados,
    sinConexion: sinConexion,
    pocas: pocas,
    umbral: UMBRAL_POCAS_CONEXIONES
  };
}

// ---------- Asistencia a clases (base: todos los inscritos) ----------

function resumenAsistencia_(base, sence, sin) {
  const todos = sence.concat(sin);
  const clases = base.clases.map(function (c, idx) {
    const hechaPor = todos.filter(function (p) {
      return p.asistencia[idx] === 'P' || p.asistencia[idx] === 'A';
    }).length;
    const cuenta = function (lista) {
      return lista.filter(function (p) { return p.asistencia[idx] === 'P'; }).length;
    };
    const pres = cuenta(todos), presSence = cuenta(sence), presSin = cuenta(sin);
    return {
      n: c.n,
      fecha: c.fecha,
      realizada: hechaPor > 0,
      presentes: pres,
      pct: porcentaje_(pres, todos.length),
      presSence: presSence,
      pctSence: porcentaje_(presSence, sence.length),
      presSin: presSin,
      pctSin: porcentaje_(presSin, sin.length)
    };
  });
  return { base: todos.length, baseSence: sence.length, baseSin: sin.length, clases: clases };
}

// ---------- Actividades por módulo (base: participantes SENCE) ----------
// Estados de cada tarea en la hoja "Actividades":
//   "Calificado" -> calificada, "Entregado" -> por calificar, cualquier otro valor ("N/E", vacío) -> sin entregar.
// La evaluación del módulo se muestra aparte; está calificada cuando la columna "Nota" del módulo tiene valor.

function resumenActividades_(ss, sence) {
  const hoja = ss.getSheetByName(HOJA_ACTIVIDADES);
  if (!hoja) throw new Error('No encuentro la pestaña "' + HOJA_ACTIVIDADES + '".');
  const datos = hoja.getDataRange().getDisplayValues();
  const enc = datos[0].map(norm_);
  const cCorreo = enc.indexOf('correo');
  exigir_(cCorreo, 'Correo', HOJA_ACTIVIDADES);

  const filas = [];
  const esSence = {};
  sence.forEach(function (p) { esSence[p.correo] = true; });
  for (let r = 1; r < datos.length; r++) {
    if (esSence[norm_(datos[r][cCorreo])]) filas.push(datos[r]);
  }

  const modulos = MODULOS_A_MOSTRAR.map(function (m) {
    const colsTarea = [];
    let colEval = -1, colNota = -1;
    enc.forEach(function (t, i) {
      const mm = /^m(\d+)\s*·\s*(.*)$/.exec(t);
      if (!mm || Number(mm[1]) !== m) return;
      if (/^tarea/.test(mm[2])) colsTarea.push(i);
      else if (/^eval/.test(mm[2])) colEval = i;
      else if (/^nota/.test(mm[2])) colNota = i;
    });

    const tareas = colsTarea.map(function (c, k) {
      const e = { n: k + 1, calificadas: 0, porCalificar: 0, sinEntregar: 0 };
      filas.forEach(function (f) {
        const v = norm_(f[c]);
        if (v === 'calificado') e.calificadas++;
        else if (v === 'entregado') e.porCalificar++;
        else e.sinEntregar++;
      });
      return e;
    });

    const ev = { calificadas: 0, porCalificar: 0, sinEntregar: 0 };
    if (colEval >= 0) {
      filas.forEach(function (f) {
        const v = norm_(f[colEval]);
        const tieneNota = colNota >= 0 && String(f[colNota]).trim() !== '';
        if (tieneNota || v === 'calificado') ev.calificadas++;
        else if (v === 'entregado') ev.porCalificar++;
        else ev.sinEntregar++;
      });
    } else {
      ev.sinEntregar = filas.length;
    }
    return { modulo: m, nombre: NOMBRES_MODULOS[m - 1] || '', tareas: tareas, evaluacion: ev };
  });
  return { base: filas.length, modulos: modulos };
}

// ---------- Utilidades ----------

function norm_(v) {
  return String(v === null || v === undefined ? '' : v).trim().toLowerCase();
}

function porcentaje_(parte, total) {
  return total ? Math.round((parte / total) * 1000) / 10 : 0;
}

function exigir_(indice, nombre, hoja) {
  if (indice < 0) {
    throw new Error('No encuentro la columna "' + nombre + '" en la pestaña "' + hoja + '".');
  }
}

function esFecha_(v) {
  return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime());
}
