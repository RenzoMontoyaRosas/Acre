// ABET · Visor temporal — todo el frontend. Secciones:
//   1. utilidades y pestañas      2. selector de sección     3. Sílabo ABET (Word editable)
//   4. Word interactivo (común)   5. formatos oficiales      6. sílabo UCSM (subir + datos extraídos)
//   7. mejoras (doc 04: Word editable + cajón de IA y propuestas)   8. currículum (doc 02 + CV subido)
//   8b. resultados del estudiante (doc 03: Excel 3 y Word 3.1 editables)   9. referencias
//   10. tema claro / oscuro   11. zona de subida del sílabo UCSM   12. menú Opciones (10–12: solo presentación)
//   13. al abrir: el último curso y la última pestaña   14. AcreBot: chat (el robot de UiPath hace el trabajo)
//
// Word interactivo: el servidor devuelve el formato oficial como HTML con una marca ⟦grupo:campo⟧
// en cada dato editable (/editable). Aquí cada marca se cambia por su campo (texto editable, lista,
// selector o casilla X) enlazado a los datos en memoria (sil, cur, mejoras). "Guardar" envía esos
// datos con los mismos endpoints de siempre; "Descargar Word" sigue dando el .docx oficial llenado.

// =================================================================== 1. utilidades
const $ = (id) => document.getElementById(id);
// Íconos de la interfaz (SVG con el mismo trazo que los de index.html; solo presentación).
const ICONO = {
  columnas: '<svg class="ico" viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M12 4v16"/></svg>',
  cerrar: '<svg class="ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>',
  descargar: '<svg class="ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4v11"/><path d="m7 10.5 5 5 5-5"/><path d="M5 20h14"/></svg>',
};
let secciones = [];
let seccionActual = null;
let resultadosEstudiante = [];

function mostrarMensaje(texto, tipo, ms = 6000) {
  $('msgGlobal').innerHTML = `<div class="msg ${tipo}">${texto}</div>`;
  clearTimeout(mostrarMensaje.reloj);
  mostrarMensaje.reloj = setTimeout(() => { $('msgGlobal').innerHTML = ''; }, ms);
}

async function api(ruta, opciones) {
  const res = await fetch(ruta, opciones);
  const cuerpo = res.status === 204 ? null : await res.json().catch(() => null);
  if (!res.ok) throw new Error((cuerpo && cuerpo.detail) ? cuerpo.detail : res.statusText);
  return cuerpo;
}
const enviarJson = (metodo, ruta, body) =>
  api(ruta, { method: metodo, headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
const subirArchivo = (ruta, archivo) => {
  const datos = new FormData();
  datos.append('archivo', archivo);
  return api(ruta, { method: 'POST', body: datos });
};

// Al recargar la página se vuelve al último curso y a la última pestaña (se recuerdan en este navegador).
const PREF_SECCION = 'acre.seccion', PREF_PESTANA = 'acre.pestana';
const recordar = (clave, valor) => {
  try { if (valor) localStorage.setItem(clave, valor); else localStorage.removeItem(clave); } catch (e) { /* sin almacenamiento */ }
};
const recordado = (clave) => { try { return localStorage.getItem(clave); } catch (e) { return null; } };

document.querySelectorAll('.tabs button').forEach(btn => {
  btn.addEventListener('click', () => {
    recordar(PREF_PESTANA, btn.dataset.tab);
    document.querySelectorAll('.tabs button').forEach(b => b.classList.remove('activo'));
    document.querySelectorAll('.panel').forEach(p => p.classList.remove('activo'));
    btn.classList.add('activo');
    $('panel-' + btn.dataset.tab).classList.add('activo');
    // Word editable pendiente de esta pestaña (cambió la sección o los datos): se arma ahora.
    Object.entries(VISORES).forEach(([v, vis]) => {
      if (vis.panel === btn.dataset.tab && vis.pendiente) mostrarEditable(v);
    });
  });
});

// Ctrl+S guarda la pestaña que está a la vista (también con el cursor dentro del documento).
function atajos(e) {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    e.preventDefault();
    if ($('panel-silabo').classList.contains('activo')) guardarSilabo();
    else if ($('panel-mejoras').classList.contains('activo')) guardarMejoras();
    else if ($('panel-curriculum').classList.contains('activo')) guardarCv();
    else if ($('panel-resultados').classList.contains('activo')) guardarRes();
  }
}
document.addEventListener('keydown', atajos);
window.addEventListener('beforeunload', (e) => { if (hayCambios()) { e.preventDefault(); e.returnValue = ''; } });
const hayCambios = () => silSucio || cvSucio || resSucio || mejoras.some(m => m.sucia && !mejoraVacia(m));

// =================================================================== 2. selector de sección
// Primero el AÑO, luego IMPAR o PAR (dos botones separados) y recién ahí la sección: la lista
// muestra solo las secciones de ese año y semestre (cPeriodo 2026-I = impar, 2026-II = par).
// Al abrir la página no se elige nada; en recargas (botón ↻, o tras subir) se conserva lo elegido.
let filtroAnio = '', filtroSem = '';  // '' = todavía sin elegir
const ELIGE = 'Elige arriba el año, el semestre y el curso.';
const anioDe = (s) => String(s.nAnio || (s.cPeriodo || '').split('-')[0]);
const semDe = (s) => (s.cPeriodo || '').split('-')[1] || '';
// En la lista: solo el curso (el docente se elige al lado); si el curso tiene dos secciones en el
// semestre se agrega el docente para distinguirlas.
const textoSeccion = (s) => {
  const mismas = secciones.filter(x => anioDe(x) === anioDe(s) && semDe(x) === semDe(s) && x.cCodCur === s.cCodCur
                                       && x.cTipoSeccion === s.cTipoSeccion).length;
  return s.cNomCur + (s.cTipoSeccion === 'PRACTICA' ? ' (práctica)' : '') + (mismas > 1 ? ` · ${s.cNombreDocente}` : '');
};
const seccionesFiltradas = () => secciones.filter(s => anioDe(s) === filtroAnio && semDe(s) === filtroSem);

// Pinta año, botones Impar/Par y la lista de secciones según los filtros elegidos.
function pintarFiltros() {
  const anios = [...new Set(secciones.map(anioDe))].sort().reverse();
  if (!anios.includes(filtroAnio)) { filtroAnio = ''; filtroSem = ''; }
  $('selAnio').innerHTML = '<option value="">-- Año --</option>' + anios.map(a => `<option value="${a}">${a}</option>`).join('');
  $('selAnio').value = filtroAnio;
  [['btnImpar', 'I'], ['btnPar', 'II']].forEach(([id, sem]) => {
    const n = secciones.filter(s => anioDe(s) === filtroAnio && semDe(s) === sem).length;
    $(id).disabled = !filtroAnio || !n;
    $(id).classList.toggle('activo', filtroSem === sem);
    $(id).title = !filtroAnio ? 'Primero elige el año' : `${n} curso(s) en el semestre ${sem === 'I' ? 'impar' : 'par'}`;
  });
  const sel = $('selSeccion'), lista = seccionesFiltradas();
  const aviso = !filtroAnio ? '-- Primero elige el año --' : !filtroSem ? '-- Elige Impar o Par --'
              : !lista.length ? '(no hay cursos)' : '-- Selecciona un curso --';
  sel.innerHTML = `<option value="">${aviso}</option>` + lista.map(s =>
    `<option value="${s.nCodSec}">${esc(textoSeccion(s))}</option>`).join('');
  sel.disabled = !lista.length;
  sel.value = lista.some(s => s.nCodSec === seccionActual) ? seccionActual : '';
}

// Deja los filtros en el año y semestre de esa sección y la elige.
async function seleccionarSeccion(nCodSec) {
  const s = secciones.find(x => x.nCodSec === nCodSec);
  if (!s) return;
  filtroAnio = anioDe(s);
  filtroSem = semDe(s);
  seccionActual = nCodSec;
  pintarFiltros();
  await cambiarSeccion();
}

const puedeDescartar = () => !hayCambios() ||
  confirm('Hay cambios sin guardar en este curso. ¿Descartarlos y cambiar de curso?');

// Cambió el año o el semestre: si la sección elegida ya no está en la lista, se deselecciona.
function aplicarFiltros() {
  pintarFiltros();
  if (seccionActual && !seccionesFiltradas().some(s => s.nCodSec === seccionActual)) {
    seccionActual = null;
    limpiarTodo(ELIGE);
  }
}

$('selAnio').addEventListener('change', () => {
  if (!puedeDescartar()) { $('selAnio').value = filtroAnio; return; }
  filtroAnio = $('selAnio').value;
  filtroSem = '';
  aplicarFiltros();
});
['btnImpar', 'btnPar'].forEach(id => $(id).addEventListener('click', () => {
  const sem = $(id).dataset.sem;
  if (sem === filtroSem || !puedeDescartar()) return;
  filtroSem = sem;
  aplicarFiltros();
}));

async function cargarSecciones() {
  try {
    const anterior = seccionActual || recordado(PREF_SECCION);  // al abrir: el último curso con el que se trabajó
    secciones = await api('/api/secciones');
    if (!secciones.length) {
      seccionActual = null;
      pintarFiltros();
      limpiarTodo('No hay cursos registrados todavía.');
    } else if (anterior && secciones.some(s => s.nCodSec === anterior)) {
      await seleccionarSeccion(anterior);
    } else {  // primera carga, o la sección elegida ya no existe
      seccionActual = null;
      pintarFiltros();
      limpiarTodo(ELIGE);
    }
  } catch (e) { mostrarMensaje('No se pudo cargar la lista de secciones: ' + e.message, 'error'); }
}

// Tras guardar: solo actualiza los datos de la lista (horas, créditos...) sin volver a cargar la pantalla.
async function refrescarListaSecciones() {
  try {
    secciones = await api('/api/secciones');
    [...$('selSeccion').options].forEach(o => {
      const s = secciones.find(x => x.nCodSec === o.value);
      if (s) o.textContent = textoSeccion(s);
    });
  } catch (e) { /* sin conexión: se deja como estaba */ }
}

$('selSeccion').addEventListener('change', async () => {
  if (!puedeDescartar()) {
    $('selSeccion').value = seccionActual || '';
    return;
  }
  if (!$('selSeccion').value) {
    seccionActual = null;
    recordar(PREF_SECCION, null);
    limpiarTodo(ELIGE);
    return;
  }
  await cambiarSeccion();
});

async function cambiarSeccion() {
  seccionActual = $('selSeccion').value;
  recordar(PREF_SECCION, seccionActual);
  await Promise.all([cargarSilabo(), cargarPestanaMejoras(), cargarCv(), cargarRes(), cargarDocentes()]);
}

// ---------- docente a cargo: un curso teórico tiene 3 o 4 docentes en el sílabo UCSM; se elige cuál
// maneja estos documentos. Cambia el docente de la sección (sus datos se conservan).
const nombreBonito = (n) => (n || '').toLowerCase().replace(/(^|[\s,(-])(\p{L})/gu, (m, a, b) => a + b.toUpperCase());

async function cargarDocentes() {
  const grupo = $('grupoDocente'), sel = $('selDocente'), sid = seccionActual;
  grupo.hidden = true;
  if (!sid) return;
  try {
    const lista = await api(`/api/secciones/${sid}/docentes`);
    if (sid !== seccionActual || lista.length < 2) return;
    const opcion = (d) => `<option value="${esc(d.cEmail)}">${esc(nombreBonito(d.cNombre))}</option>`;
    const docentes = lista.filter(d => d.cRol !== 'Jefe de prácticas'), jefes = lista.filter(d => d.cRol === 'Jefe de prácticas');
    sel.innerHTML = docentes.map(opcion).join('') +
      (jefes.length ? `<optgroup label="Jefes de práctica">${jefes.map(opcion).join('')}</optgroup>` : '');
    sel.value = sel.dataset.actual = (lista.find(d => d.bActual) || lista[0]).cEmail;
    grupo.hidden = false;
  } catch (e) { /* sin datos UCSM: no hay a quién elegir */ }
}

$('selDocente').addEventListener('change', async () => {
  const sel = $('selDocente');
  if (!puedeDescartar()) { sel.value = sel.dataset.actual; return; }
  sel.disabled = true;
  try {
    const r = await enviarJson('PUT', `/api/secciones/${seccionActual}/docente`, { cEmail: sel.value });
    secciones = await api('/api/secciones');
    silSucio = false;
    cvSucio = false;
    resSucio = false;
    mejoras = [];
    await seleccionarSeccion(r.nCodSec);
    mostrarMensaje(r.mensaje, 'ok');
  } catch (e) {
    sel.value = sel.dataset.actual;
    mostrarMensaje('No se pudo cambiar el docente: ' + e.message, 'error');
  } finally { sel.disabled = false; }
});

// Deja todos los paneles en blanco, sin sección elegida.
function limpiarTodo(mensaje) {
  ['contextoSilabo', 'contextoMejoras', 'contextoCv', 'contextoRes', 'contextoSilaboUcsm'].forEach(id => { $(id).textContent = ''; });
  $('grupoDocente').hidden = true;
  sil = silVacio();
  cur = {};
  pintarMasDatos();
  marcarSil(false);
  mejoras = [];
  mejSel = null;
  marcarEstadoMej();
  pintarCajon();
  $('mejPromptIA').value = '';
  marcarPrompt(false);
  cv = null;
  marcarCv(false);
  mostrarCvExtraido(null);
  medicion = null;
  marcarRes(false);
  rutaPdfUcsm = null;
  Object.keys(VISORES).forEach(v => {
    Object.assign(VISORES[v], { vista: null, pendiente: false });
    VISORES[v].turno++;  // descarta cargas en curso
    actualizarSelectorArchivos(v);
    $(v + 'DescargarWord').removeAttribute('href');
    mostrarVisor(v, 'vacio', mensaje);
    pintarLado(v);
  });

  $('silUcsmAvisos').innerHTML = '';
  $('silUcsmFrame').style.display = 'none';
  $('silUcsmVacio').style.display = '';
  $('silUcsmVacio').textContent = mensaje || 'Elige un curso primero.';
  mostrarDatosUcsm(null);
}

window.addEventListener('DOMContentLoaded', cargarSecciones);

// =================================================================== 3. Sílabo ABET (Word editable)
// sil = campos del sílabo (F1) · cur = I. Información general (vive en CURSOS). Los editan los
// campos del documento; "Guardar" los manda con PUT /curso y PUT /silabo (como antes).
let sil = {}, cur = {}, silSucio = false;
const silVacio = () => ({ cFormato: 'SIMPLE', cResolucion: '', cSumilla: '', cMetodologia: '', cFormulaEval: '',
                          cDetalleEval: '', cCompetencias: [], cUnidades: [], cLaboratorios: [], cBibliografia: [],
                          cAporteResultados: {}, aPrerrequisitosUcsm: [] });
const CAMPOS_CURSO = ['nSemestre', 'nCreditos', 'nHorasTeo', 'nHorasPra', 'nHorasLab', 'cCondicion', 'cPrerrequisitos'];

function marcarSil(sucio) {
  silSucio = sucio;
  $('silEstado').textContent = sucio ? 'Sin guardar' : (seccionActual ? 'Guardado' : '');
  $('silEstado').classList.toggle('sucio', sucio);
}

// "Más datos": formato y resolución (no salen en el Word).
function pintarMasDatos() {
  $('silFormato').value = sil.cFormato || 'SIMPLE';
  $('silResolucion').value = sil.cResolucion || '';
}
$('silFormato').addEventListener('change', () => { sil.cFormato = $('silFormato').value; marcarSil(true); });
$('silResolucion').addEventListener('input', () => { sil.cResolucion = $('silResolucion').value; marcarSil(true); });

async function cargarSilabo() {
  const ctx = secciones.find(s => s.nCodSec === seccionActual);
  const contexto = ctx ? `${ctx.cNomCur} · ${ctx.cNombreDocente} · ${ctx.cPeriodo}` : '';
  $('contextoSilabo').textContent = contexto;
  $('contextoSilabo').title = contexto;
  cur = Object.fromEntries(CAMPOS_CURSO.map(c => [c, ctx?.[c] ?? (c.startsWith('nHoras') ? 0 : null)]));
  await cargarCatalogoSO();
  sil = silVacio();
  rutaPdfUcsm = null;
  try {
    const r = await api(`/api/secciones/${seccionActual}/silabo`);
    Object.keys(sil).forEach(k => { if (r[k] !== null && r[k] !== undefined) sil[k] = r[k]; });
    rutaPdfUcsm = r.cRutaPdfUcsm || null;
  } catch (e) { /* 404: la sección todavía no tiene sílabo -> documento en blanco */ }
  sil.cBibliografia = sil.cBibliografia.map(b => (typeof b === 'string' ? { referencia: b } : b));
  Object.entries(sil.cAporteResultados || {}).forEach(([k, v]) => {  // antes se marcaba A/R; el formato aprobado usa D/I
    if ({ A: 'D', R: 'I' }[v]) sil.cAporteResultados[k] = { A: 'D', R: 'I' }[v];
  });
  sil.cUnidades = sil.cUnidades.map(u => ({ ...u, temas: u.temas || [] }));
  Object.keys(VISORES).forEach(v => pintarLado(v));
  pintarMasDatos();
  marcarSil(false);
  actualizarSelectorArchivos('sil', 'editable');
  verEditable('sil');

  $('contextoSilaboUcsm').textContent = contexto;
  $('silUcsmAvisos').innerHTML = '';
  $('silUcsmVacio').textContent = 'Todavía no se subió el sílabo UCSM de esta sección.';
  mostrarPreviewUcsm();
  await cargarDatosUcsm(seccionActual);
}

// Cambia cada marca del Sílabo ABET por su campo editable.
function montarSilabo(doc) {
  const cambio = () => marcarSil(true);
  reemplazarMarcas(doc, (clave) => {
    const [grupo, campo] = clave.split(':');
    if (grupo === 'cur') return { el: campoCurso(doc, campo, cambio) };
    if (grupo === 'so') {
      return { el: selector(doc, [['', ''], ['D', 'D'], ['I', 'I']], sil.cAporteResultados[campo] || '', (v) => {
        if (v) sil.cAporteResultados[campo] = v; else delete sil.cAporteResultados[campo];
        cambio();
      }, 'ed-sel so', 'D: Aporte · I: Relacionado · En blanco: no trabaja el resultado') };
    }
    if (grupo === 'sil') return { el: seccionSilabo(doc, campo, cambio), bloque: true };
    return null;
  });
}

// I. Información general: semestre, créditos, horas, prerrequisitos y condición.
function campoCurso(doc, campo, cambio) {
  if (campo === 'horas') {  // "6  (2 Teoría + 4 prácticas)" como en el sílabo aprobado; el total se calcula solo
    const total = doc.createElement('span');
    total.title = 'Total (se calcula solo)';
    const practicas = () => (Number(cur.nHorasPra) || 0) + (Number(cur.nHorasLab) || 0);
    const sumar = () => { total.textContent = (Number(cur.nHorasTeo) || 0) + practicas(); };
    const teoria = editable(doc, { valor: cur.nHorasTeo ?? 0, numero: true, ph: '0',
      alCambiar: (v) => { cur.nHorasTeo = Number(v) || 0; sumar(); cambio(); } });
    // prácticas = práctica de aula + laboratorio (en la base siguen separadas; se ajusta el laboratorio)
    const pract = editable(doc, { valor: practicas(), numero: true, ph: '0',
      alCambiar: (v) => { const n = Number(v) || 0, aula = Math.min(Number(cur.nHorasPra) || 0, n);
                          cur.nHorasPra = aula; cur.nHorasLab = n - aula; sumar(); cambio(); } });
    const span = doc.createElement('span');
    span.append(total, '  (', teoria, ' Teoría + ', pract, ' prácticas)');
    sumar();
    return span;
  }
  if (campo === 'cCondicion') {
    const opciones = [['', ''], ['Obligatorio', 'Obligatorio'], ['Electivo', 'Electivo']];
    if (cur.cCondicion && !opciones.some(o => o[0] === cur.cCondicion)) opciones.push([cur.cCondicion, cur.cCondicion]);
    return selector(doc, opciones, cur.cCondicion || '', (v) => { cur.cCondicion = v || null; cambio(); }, 'ed-sel');
  }
  if (campo === 'nSemestre' || campo === 'nCreditos') {
    return editable(doc, { valor: cur[campo], numero: true, ph: '—',
                           alCambiar: (v) => { cur[campo] = v === '' ? null : Number(v); cambio(); } });
  }
  if (campo === 'cPrerrequisitos' && sil.aPrerrequisitosUcsm.length) {
    // Seleccionable con los prerrequisitos del sílabo UCSM (nunca el mismo curso); puede quedar vacío.
    const lista = sil.aPrerrequisitosUcsm;
    const opciones = [['', ''], ...lista.map(t => [t, t])];
    if (lista.length > 1) opciones.push([lista.join(', '), lista.join(', ')]);
    if (cur.cPrerrequisitos && !opciones.some(o => o[0] === cur.cPrerrequisitos)) {
      opciones.push([cur.cPrerrequisitos, cur.cPrerrequisitos]);
    }
    return selector(doc, opciones, cur.cPrerrequisitos || '', (v) => { cur.cPrerrequisitos = v || null; cambio(); },
                    'ed-sel', 'Prerrequisitos según el sílabo UCSM (puede quedar vacío)');
  }
  return editable(doc, { valor: cur[campo], ph: '', alCambiar: (v) => { cur[campo] = v || null; cambio(); } });
}

const TEXTOS_SECCION = {
  metodologia: ['cMetodologia', 'Escribe la metodología del curso…'],
  detalle: ['cDetalleEval', 'ET1: Evaluación Teoría Primera fase.'],
};
const dos = (n) => String(n).padStart(2, '0');

// II a IX: un campo por sección del formato (texto, o lista con "+ Agregar" y "×").
function seccionSilabo(doc, campo, cambio) {
  if (campo === 'sumilla') {
    const div = doc.createElement('div');
    div.className = 'solo-lectura';
    div.title = 'Viene del sílabo UCSM ya aprobado: no se modifica aquí.';
    div.textContent = sil.cSumilla || '(Sin sumilla: sube el sílabo UCSM en la pestaña "Sílabo".)';
    return div;
  }
  if (TEXTOS_SECCION[campo]) {
    const [c, ph] = TEXTOS_SECCION[campo];
    return editable(doc, { valor: sil[c], ph, multilinea: true, alCambiar: (v) => { sil[c] = v; cambio(); } });
  }
  const texto = (lista, i, prop, ph, extra = {}) => editable(doc, { valor: prop ? lista[i][prop] : lista[i], ph, ...extra,
    alCambiar: (v) => { if (prop) lista[i][prop] = v; else lista[i] = v; cambio(); } });
  // Cada lista como en el sílabo aprobado (documentos/abet.py arma el Word igual).
  const GRUPOS_BIB = [['BASICA', 'BÁSICA'], ['COMPLEMENTARIA', 'COMPLEMENTARIA'], ['WEB', 'EXTERNA ENLACE WEB']];
  const tipoBib = (r) => r.tipo || 'BASICA';
  const listas = {
    competencias: { lista: sil.cCompetencias, clase: 'competencias', agregar: 'Agregar competencia', nuevo: () => '',
      item: (l, i, k) => [`${k + 1}. `, texto(l, i, null, 'Competencia del curso')] },
    unidades: { lista: sil.cUnidades, clase: 'unidades', agregar: 'Agregar unidad', nuevo: () => ({ titulo: '', horas: null, temas: [] }),
      item: (l, i, k) => {
        const titulo = doc.createElement('div');
        titulo.className = 'tit';
        const horas = editable(doc, { valor: l[i].horas, numero: true, ph: '0',
          alCambiar: (v) => { l[i].horas = v === '' ? null : Number(v); cambio(); } });
        titulo.append(`${k + 1}. `, texto(l, i, 'titulo', 'Título de la unidad'), ' (', horas, ' horas)');
        const temas = doc.createElement('div');
        temas.append(editable(doc, { valor: (l[i].temas || []).join(' / '), ph: 'Temas, separados por /', multilinea: true,
          alCambiar: (v) => { l[i].temas = v.split('/').map(t => t.trim()).filter(Boolean); cambio(); } }));
        return [titulo, temas];
      } },
    laboratorios: { lista: sil.cLaboratorios, clase: 'laboratorios', agregar: 'Agregar sesión', nuevo: () => ({ titulo: '' }),
      item: (l, i, k) => [`${k + 1}° SESIÓN: `, texto(l, i, 'titulo', 'Tema de la sesión')] },
    bibliografia: { lista: sil.cBibliografia, clase: 'bibliografia', agregar: 'Agregar referencia', nuevo: () => ({ referencia: '' }),
      // BÁSICA, COMPLEMENTARIA y EXTERNA ENLACE WEB, con numeración seguida
      orden: (l) => GRUPOS_BIB.flatMap(([g]) => l.map((r, i) => [r, i]).filter(([r]) => tipoBib(r) === g).map(([, i]) => i)),
      antes: (l, i, previo) => {
        if (previo !== null && tipoBib(l[previo]) === tipoBib(l[i])) return null;
        const cab = doc.createElement('div');
        cab.className = 'grupo' + (tipoBib(l[i]) === 'WEB' ? ' web' : '') + (previo !== null ? ' sigue' : '');
        cab.textContent = GRUPOS_BIB.find(([g]) => g === tipoBib(l[i]))[1];
        return cab;
      },
      claseItem: (l, i) => (tipoBib(l[i]) === 'WEB' ? 'web' : 'libro'),
      item: (l, i, k, repintar) => {
        const num = doc.createElement('span');
        num.className = 'num';
        num.textContent = tipoBib(l[i]) === 'WEB' ? `${k + 1}. ` : `${k + 1}.`;
        return [num, texto(l, i, 'referencia', 'Autor (Año) Título. Editorial'),
        selector(doc, GRUPOS_BIB.map(([g, t]) => [g, t]), tipoBib(l[i]),
          (v) => { l[i].tipo = v; cambio(); repintar(); }, 'ui chip-tipo', 'Grupo de la referencia en el sílabo')];
      } },
  };
  return listas[campo] ? listaEditable(doc, listas[campo], cambio) : doc.createTextNode('');
}

async function guardarSilabo() {
  if (!seccionActual) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  const boton = $('silGuardar');
  boton.disabled = true;
  try {
    await enviarJson('PUT', `/api/secciones/${seccionActual}/curso`, {
      nSemestre: cur.nSemestre ?? null, nCreditos: cur.nCreditos ?? null,
      nHorasTeo: Number(cur.nHorasTeo) || 0, nHorasPra: Number(cur.nHorasPra) || 0, nHorasLab: Number(cur.nHorasLab) || 0,
      cCondicion: cur.cCondicion || null, cPrerrequisitos: (cur.cPrerrequisitos || '').trim() || null,
    });
    const limpio = (t) => (t || '').trim() || null;
    await enviarJson('PUT', `/api/secciones/${seccionActual}/silabo`, {
      cFormato: sil.cFormato || 'SIMPLE', cResolucion: limpio(sil.cResolucion), cMetodologia: limpio(sil.cMetodologia),
      cFormulaEval: limpio(sil.cFormulaEval), cDetalleEval: limpio(sil.cDetalleEval),
      cCompetencias: sil.cCompetencias.map(t => (t || '').trim()).filter(Boolean),
      cUnidades: sil.cUnidades.filter(u => (u.titulo || '').trim()).map((u, i) => (
        { numero: i + 1, titulo: u.titulo.trim(), horas: u.horas ?? null, temas: u.temas || [] })),
      cLaboratorios: sil.cLaboratorios.filter(l => (l.titulo || '').trim()).map((l, i) => ({ numero: i + 1, titulo: l.titulo.trim() })),
      cBibliografia: sil.cBibliografia.filter(b => (b.referencia || '').trim()).map(b => (
        b.tipo ? { referencia: b.referencia.trim(), tipo: b.tipo } : { referencia: b.referencia.trim() })),
      cAporteResultados: sil.cAporteResultados,
    });
    marcarSil(false);
    mostrarMensaje('Sílabo guardado.', 'ok');
    await refrescarListaSecciones();
    if (VISORES.mej.vista === 'editable') verEditable('mej', true);  // la cabecera de Mejoras usa las horas
  } catch (e) { mostrarMensaje('No se pudo guardar: ' + e.message, 'error'); }
  finally { boton.disabled = false; }
}

// =================================================================== 4. Word interactivo (común a Sílabo ABET y Mejoras)
// Un visor por pestaña: 'sil' y 'mej'. Ids: xxxSelectorArchivo, xxxDocFrame (Word editable),
// xxxRefFrame (formato en blanco / ejemplo), xxxVisorVacio, xxxDescargarWord, xxxDescargarOriginal.
// El Word editable se arma cuando su pestaña está a la vista (pendiente = se arma al abrirla).
let rutaPdfUcsm = null;  // cRutaPdfUcsm de la sección actual (o null); se ve en la pestaña Sílabo
const VISORES = {
  sil: { panel: 'silabo', docx: (s) => `/api/secciones/${s}/silabo/abet-docx`,
         editable: (s) => `/api/secciones/${s}/silabo/abet-docx/editable`, montar: (d) => montarSilabo(d),
         formato: 'SILABO_ABET_FORMATO', ejemplo: 'SILABO_ABET_EJEMPLO',
         textos: { editable: 'Mi Sílabo ABET (editable)', formato: 'Formato en blanco',
                   ejemplo: 'Ejemplo oficial' } },
  mej: { panel: 'mejoras', docx: (s) => `/api/secciones/${s}/mejoras/docx`,
         editable: (s) => `/api/secciones/${s}/mejoras/docx/editable?bloques=${ejecutadas().length}`,
         montar: (d) => montarMejoras(d), formato: 'MEJORAS_FORMATO', ejemplo: 'MEJORAS_EJEMPLO',
         textos: { editable: 'Mi informe de Mejoras (editable)', formato: 'Formato en blanco',
                   ejemplo: 'Ejemplo oficial' } },
  cv: { panel: 'curriculum', docx: (s) => `/api/secciones/${s}/cv/docx`,
        editable: (s) => `/api/secciones/${s}/cv/docx/editable`, montar: (d) => montarCv(d),
        formato: 'CV_FORMATO', ejemplo: 'CV_EJEMPLO',
        textos: { editable: 'Mi Currículum (editable)', formato: 'Formato en blanco', ejemplo: 'Ejemplo oficial' } },
  // Resultados del estudiante: dos documentos editables (Excel 3 y Word 3.1); se arman con lo que hay en
  // memoria (POST), así al cambiar de uno a otro no se pierde lo que todavía no se guardó.
  res: { panel: 'resultados',
         docx: (s) => `/api/secciones/${s}/resultados/${resDoc === 'excel' ? 'xlsx' : 'docx'}`,
         editable: (s) => `/api/secciones/${s}/resultados/${resDoc === 'excel' ? 'editable' : 'word/editable'}`,
         peticion: () => ({ method: 'POST', headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({ celdas: medicion ? medicion.celdas : null, word: medicion ? medicion.word : null,
                                                   hoja: resHoja }) }),
         montar: (d) => (resDoc === 'excel' ? montarExcelRes(d) : montarWordRes(d)),
         formato: 'RESULTADOS_PLANTILLA', ejemplo: 'RESULTADOS_EJEMPLO',
         textos: { editable: 'Mis Resultados (editable)', formato: 'Formato en blanco', ejemplo: 'Ejemplo oficial' } },
};
Object.values(VISORES).forEach(vis => Object.assign(vis, { vista: null, pendiente: false, urlObjeto: null, turno: 0 }));

function actualizarSelectorArchivos(v, seleccionar) {
  const vis = VISORES[v], sel = $(v + 'SelectorArchivo');
  if (!seccionActual) {
    sel.innerHTML = '<option value="">(elige una sección)</option>';
    sel.disabled = true;
    return;
  }
  sel.disabled = false;
  sel.innerHTML = Object.entries(vis.textos).map(([valor, texto]) => `<option value="${valor}">${texto}</option>`).join('');
  sel.value = seleccionar || vis.vista || 'editable';
  $(v + 'DescargarWord').href = vis.docx(seccionActual);
}

function cambiarVistaSeleccionada(v) {
  const valor = $(v + 'SelectorArchivo').value;
  if (valor === 'formato' || valor === 'ejemplo') mostrarPlantilla(v, valor);
  else mostrarEditable(v);
}

// cual: 'doc' (Word editable) | 'ref' (formato/ejemplo) | 'vacio' (mensaje).
function mostrarVisor(v, cual, html) {
  $(v + 'DocFrame').style.display = cual === 'doc' ? '' : 'none';
  $(v + 'RefFrame').style.display = cual === 'ref' ? '' : 'none';
  $(v + 'VisorVacio').innerHTML = cual === 'vacio' ? (html || '') : '';
  $(v + 'DescargarOriginal').style.display = cual === 'ref' ? '' : 'none';
  $(v + 'DescargarWord').style.display = cual === 'ref' ? 'none' : '';
}

// Formato en blanco o ejemplo oficial: tal cual (PDF) o el Word como página, en su propio iframe.
async function mostrarPlantilla(v, vista) {
  const vis = VISORES[v], codigo = vis[vista], turno = ++vis.turno;
  vis.vista = vista;
  mostrarVisor(v, 'vacio', 'Cargando…');
  $(v + 'DescargarOriginal').href = `/api/plantillas/${codigo}?descargar=1`;
  try {
    const res = await fetch(`/api/plantillas/${codigo}/vista`);
    if (turno !== vis.turno) return;
    if (!res.ok) {
      const cuerpo = await res.json().catch(() => null);
      mostrarVisor(v, 'vacio', ((cuerpo && cuerpo.detail) || 'No se pudo mostrar.') +
        `<br><a href="/api/plantillas/${codigo}?descargar=1">Descargar el archivo original</a>.`);
      return;
    }
    if (vis.urlObjeto) URL.revokeObjectURL(vis.urlObjeto);
    vis.urlObjeto = URL.createObjectURL(await res.blob());
    $(v + 'RefFrame').src = vis.urlObjeto;
    mostrarVisor(v, 'ref');
  } catch (e) { mostrarVisor(v, 'vacio', 'No se pudo conectar con el servidor.'); }
}

// Arma el Word editable: pide el HTML con marcas, lo carga (srcdoc: mismo origen) y pone los campos.
// conservar = mantener la posición de lectura (al agregar/quitar bloques o tras la IA).
async function mostrarEditable(v, conservar = false, alTerminar = null) {
  if (!seccionActual) return;
  const vis = VISORES[v], frame = $(v + 'DocFrame'), turno = ++vis.turno;
  vis.vista = 'editable';
  vis.pendiente = false;
  if ($(v + 'SelectorArchivo').value !== 'editable') $(v + 'SelectorArchivo').value = 'editable';
  const scroll = conservar && frame.contentWindow ? frame.contentWindow.scrollY : 0;
  if (!conservar || frame.style.display === 'none') mostrarVisor(v, 'vacio', 'Cargando…');
  try {
    const res = await fetch(vis.editable(seccionActual), vis.peticion ? vis.peticion() : undefined);
    if (turno !== vis.turno) return;
    if (!res.ok) {
      const cuerpo = await res.json().catch(() => null);
      mostrarVisor(v, 'vacio', ((cuerpo && cuerpo.detail) || 'No se pudo armar el documento.') +
        `<br><a href="${vis.docx(seccionActual)}">Descargar el Word llenado</a>.`);
      return;
    }
    const html = await res.text();
    frame.onload = () => {
      if (turno !== vis.turno) return;
      const doc = frame.contentDocument;
      prepararDocumento(doc);
      vis.montar(doc);
      mostrarVisor(v, 'doc');
      frame.contentWindow.dispatchEvent(new Event('resize'));  // reajusta el ancho de la hoja
      frame.contentWindow.scrollTo(0, scroll);
      if (alTerminar) alTerminar(doc);
    };
    frame.srcdoc = html;
  } catch (e) { mostrarVisor(v, 'vacio', 'No se pudo conectar con el servidor.'); }
}

// Muestra el Word editable: ya, si su pestaña está a la vista; si no, al abrirla.
function verEditable(v, conservar = false) {
  const vis = VISORES[v];
  vis.vista = 'editable';
  vis.pendiente = !$('panel-' + vis.panel).classList.contains('activo');
  if (!vis.pendiente) mostrarEditable(v, conservar);
}

// Estilos de los campos dentro del documento (solo en pantalla: el Word descargado sale limpio).
const CSS_EDITABLE = `
  .ed { outline: none; border-radius: 2px; cursor: text; background: rgba(255,214,102,.22);
        box-shadow: inset 0 -1px 0 rgba(190,140,30,.35); transition: background .1s; }
  .ed:hover { background: rgba(255,214,102,.5); }
  .ed:focus { background: #fffbea; box-shadow: 0 0 0 2px rgba(122,31,43,.45); }
  .ed:empty::before { content: attr(data-ph); color: #9a9a9a; font-style: italic; font-weight: normal; }
  div.ed { display: block; white-space: pre-wrap; min-height: 1.2em; }
  span.ed.num { display: inline-block; min-width: 1.4em; text-align: center; }
  .solo-lectura { cursor: default; border-radius: 2px; }
  .solo-lectura:hover { background: #f0f0f0; }
  select.ed-sel { -webkit-appearance: none; appearance: none; border: 0; margin: 0; padding: 0 3px; font: inherit; color: inherit;
                  background: rgba(255,214,102,.22); border-radius: 2px; cursor: pointer; text-align: center; text-align-last: center; }
  select.ed-sel:hover { background: rgba(255,214,102,.5); }
  select.ed-sel { min-width: 2.5em; }
  select.ed-sel.so { width: 100%; }
  .ui { font: 11px system-ui, sans-serif; }
  select.chip-tipo { margin-left: 6px; border: 1px solid #ddd; border-radius: 10px; padding: 0 4px; color: #666; background: #fafafa;
                     vertical-align: 1px; opacity: .6; cursor: pointer; }
  .lista .item:hover select.chip-tipo, select.chip-tipo:focus { opacity: 1; }
  .lista .item { position: relative; }
  .lista.competencias > .item { margin-left: 24px; text-align: justify; }       /* 18 pt */
  .lista.unidades > .item { margin-bottom: 1.15em; text-align: justify; }       /* justificado, y línea en blanco entre unidades */
  .lista.unidades .tit { font-weight: bold; }
  .lista.bibliografia > .grupo { font-weight: bold; margin-bottom: 1.15em; }
  .lista.bibliografia > .grupo.web { margin-bottom: 0; }
  .lista.bibliografia > .grupo.sigue { margin-top: 1.15em; }
  .lista.bibliografia > .item.libro { margin-left: 48px; text-indent: -24px; }  /* número a 18 pt, texto a 36 pt */
  .lista.bibliografia > .item.libro > .num { display: inline-block; width: 24px; text-indent: 0; font-size: 10pt; }
  button.ui { cursor: pointer; border: 1px solid #d9b3b8; background: #fff; color: #7a1f2b; border-radius: 4px; padding: 1px 7px; }
  button.ui:hover { background: #7a1f2b; color: #fff; }
  .lista .item > button.quitar { position: absolute; right: -30px; top: 0; opacity: 0; }
  .lista .item:hover > button.quitar, .lista .item:focus-within > button.quitar { opacity: 1; }
  /* "+ Agregar…" no ocupa lugar (el documento queda igual al formato): aparece al pasar el mouse */
  .lista { position: relative; }
  .lista > button.agregar { border-style: dashed; margin: 2px 0 0; opacity: 0; position: absolute; left: 0; top: 100%;
                            z-index: 2; white-space: nowrap; text-indent: 0; }
  .lista:hover > button.agregar, .lista > button.agregar:focus { opacity: 1; }
  .lista:not(:has(.item)) { min-height: 1.15em; }
  .lista:not(:has(.item)) > button.agregar { position: static; opacity: .6; }
  .lista.bibliografia select.chip-tipo { position: absolute; right: -150px; top: 0; margin: 0; text-indent: 0; }
  .lista .item:not(:hover) > select.chip-tipo:not(:focus) { opacity: 0; }
  .ed-x { display: inline-block; min-width: 2.2em; min-height: 1.1em; cursor: pointer; border-radius: 2px;
          background: rgba(255,214,102,.22); text-align: center; user-select: none; }
  .ed-x:hover { background: rgba(255,214,102,.55); }
  /* Botones de cada mejora (IA · prompt · eliminar): fuera de la tabla, en el margen izquierdo de la hoja */
  td:has(> div .acciones), td:has(.acciones) { position: relative; }
  .acciones { position: absolute; right: calc(100% + 6px); top: 50%; transform: translateY(-50%);
              display: flex; flex-direction: column; gap: 5px; }
  .acciones button.ui { width: 28px; height: 28px; padding: 0; display: flex; align-items: center; justify-content: center;
                        border-radius: 6px; border: 1px solid #d9b3b8; background: #fff; color: #7a1f2b;
                        box-shadow: 0 1px 2px rgba(0,0,0,.12); font: 700 11px system-ui, sans-serif; }
  .acciones button.ui svg { width: 15px; height: 15px; fill: none; stroke: currentColor; stroke-width: 2;
                            stroke-linecap: round; stroke-linejoin: round; }
  .acciones button.ia { background: #7a1f2b; border-color: #7a1f2b; color: #fff; }
  .acciones button.ia:hover { background: #5e1721; }
  .acciones button.ia:disabled { opacity: .6; cursor: progress; }
  .acciones button.borrar:hover { background: #b42318; border-color: #b42318; color: #fff; }
  /* Currículum: viñetas "•" como en el formato (el texto empieza 9 pt adentro) */
  .lista.cv > .item { padding-left: 12px; text-align: justify; }
  .lista.cv > .item > .vin { position: absolute; left: 0; top: 0; }
  .lista.cv > .item > div.ed { min-height: 1.15em; }
  .lista.cv-enlaces > .item { text-align: left; }
  .lista.cv-enlaces .etq { font-weight: bold; }
  .lista.cv > button.agregar { left: auto; right: -30px; top: auto; bottom: 0; margin: 0; padding: 0 6px; }
  @media print { .ui, .acciones { display: none !important; } .ed, .ed-x, select.ed-sel { background: none !important; box-shadow: none !important; } }
`;

function prepararDocumento(doc) {
  const estilo = doc.createElement('style');
  estilo.textContent = CSS_EDITABLE;
  doc.head.appendChild(estilo);
  doc.addEventListener('keydown', atajos);
}

// Deja el cursor al final del texto de un campo editable.
function cursorAlFinal(el) {
  const doc = el.ownerDocument, rango = doc.createRange(), sel = doc.getSelection();
  rango.selectNodeContents(el);
  rango.collapse(false);
  sel.removeAllRanges();
  sel.addRange(rango);
}

// Recorre el texto del documento y cambia cada ⟦clave⟧ por lo que devuelva crear(clave):
// {el} va en el mismo lugar del texto; {el, bloque: true} reemplaza su párrafo entero (con el
// mismo formato: sangría, alineación, fuente), para listas y textos de varias líneas.
function reemplazarMarcas(doc, crear) {
  const recorrido = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT);
  const nodos = [];
  for (let n = recorrido.nextNode(); n; n = recorrido.nextNode()) if (n.nodeValue.includes('⟦')) nodos.push(n);
  nodos.forEach(nodo => {
    const frag = doc.createDocumentFragment();
    let bloque = null;
    nodo.nodeValue.split(/(⟦[^⟧]*⟧)/).forEach(parte => {
      const m = /^⟦([^⟧]*)⟧$/.exec(parte);
      if (!m) { if (parte) frag.append(parte); return; }
      const w = crear(m[1]);
      if (!w) return;
      if (w.bloque) bloque = w.el; else frag.append(w.el);
    });
    const padre = nodo.parentElement, p = padre.closest('p');
    if (bloque && p) {
      const div = doc.createElement('div');
      div.setAttribute('style', (p.getAttribute('style') || '') + ';' + (padre !== p ? padre.getAttribute('style') || '' : ''));
      div.append(bloque);
      p.replaceWith(div);
    } else {
      nodo.replaceWith(frag);
    }
  });
}

// Texto editable (sin formato). numero = solo dígitos; multilinea = Enter hace salto de línea.
function editable(doc, { valor, ph = '', multilinea = false, numero = false, alCambiar, alPegar = null }) {
  const el = doc.createElement(multilinea ? 'div' : 'span');
  el.className = 'ed' + (numero ? ' num' : '');
  try { el.contentEditable = 'plaintext-only'; } catch (e) { el.contentEditable = 'true'; }
  if (el.contentEditable !== 'plaintext-only') el.contentEditable = 'true';
  el.spellcheck = !numero;
  el.dataset.ph = ph;
  el.textContent = valor === null || valor === undefined ? '' : String(valor);
  el.addEventListener('input', () => {
    let v = el.innerText.replace(/ /g, ' ');
    if (!multilinea) v = v.replace(/\s*\n\s*/g, ' ');
    if (numero && /\D/.test(v)) { v = v.replace(/\D/g, ''); el.textContent = v; }
    if (!v.trim() && el.innerHTML) el.innerHTML = '';  // vacío de verdad: vuelve a verse la ayuda gris
    alCambiar(multilinea ? v.replace(/\s+$/, '') : v.trim());
  });
  el.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !multilinea) { e.preventDefault(); el.blur(); }
    if (numero && e.key.length === 1 && !/\d/.test(e.key) && !e.ctrlKey && !e.metaKey) e.preventDefault();
  });
  el.addEventListener('paste', (e) => {  // pegar siempre como texto plano
    e.preventDefault();
    let t = (e.clipboardData || window.clipboardData).getData('text/plain');
    if (alPegar && alPegar(t)) return;  // lo resolvió quien creó el campo (p.ej. varias viñetas del CV)
    if (!multilinea) t = t.replace(/\s*\n\s*/g, ' ');
    doc.execCommand('insertText', false, t);
  });
  return el;
}

function selector(doc, opciones, valor, alCambiar, clase, titulo) {
  const sel = doc.createElement('select');
  sel.className = clase;
  if (titulo) sel.title = titulo;
  opciones.forEach(([v, t]) => { const o = doc.createElement('option'); o.value = v; o.textContent = t; sel.appendChild(o); });
  sel.value = valor;
  sel.addEventListener('change', () => alCambiar(sel.value));
  return sel;
}

function negrita(doc, texto) {
  const b = doc.createElement('b');
  b.textContent = texto;
  return b;
}

function botonUi(doc, texto, titulo, alClic, clase = '') {
  const b = doc.createElement('button');
  b.type = 'button';
  b.className = 'ui ' + clase;
  b.textContent = texto;
  b.title = titulo;
  b.contentEditable = 'false';
  b.addEventListener('click', alClic);
  return b;
}

// Lista editable: cada ítem con su "×" y "+ Agregar…" al final (solo se ven al pasar el mouse).
// cfg.orden: en qué orden se muestran (p.ej. bibliografía por grupos); cfg.antes: encabezado de grupo;
// cfg.item(lista, i, k, repintar): k = posición que se ve (para numerar 1, 2, 3…).
function listaEditable(doc, cfg, cambio) {
  const cont = doc.createElement('div');
  cont.className = 'lista' + (cfg.clase ? ' ' + cfg.clase : '');
  const pintar = (enfocar = null, alFinal = false) => {
    if (cfg.alPintar) cfg.alPintar(cfg.lista);  // p.ej. el CV: una viñeta vacía si la lista quedó sin ítems
    cont.replaceChildren();
    const orden = cfg.orden ? cfg.orden(cfg.lista) : cfg.lista.map((_, i) => i);
    orden.forEach((i, k) => {
      const cab = cfg.antes ? cfg.antes(cfg.lista, i, k ? orden[k - 1] : null) : null;
      if (cab) cont.append(cab);
      const fila = doc.createElement('div');
      fila.className = 'item' + (cfg.claseItem ? ' ' + cfg.claseItem(cfg.lista, i) : '');
      fila.dataset.i = i;
      fila.append(...cfg.item(cfg.lista, i, k, (enfocar = null, alFinal = false) => pintar(enfocar, alFinal)));
      fila.append(botonUi(doc, '×', 'Quitar', () => { cfg.lista.splice(i, 1); cambio(); pintar(); }, 'quitar'));
      cont.append(fila);
    });
    cont.append(botonUi(doc, '+ ' + cfg.agregar, cfg.tituloAgregar || '', () => {
      cfg.lista.push(cfg.nuevo()); cambio(); pintar(cfg.lista.length - 1);
    }, 'agregar'));
    if (enfocar !== null) {
      const campo = cont.querySelector(`.item[data-i="${enfocar}"] .ed`);
      if (campo) { campo.focus(); if (alFinal) cursorAlFinal(campo); }
    }
  };
  pintar();
  return cont;
}

// ---------- doble columna: sílabo UCSM o ejemplo oficial a la izquierda del Word editable
// Un botón la muestra / oculta; el divisor se arrastra para cambiar el ancho. Lo elegido
// (abierta, qué documento y ancho) se recuerda en este navegador.
const PREF_LADO = 'acre.dobleColumna';
const prefLado = (() => { try { return JSON.parse(localStorage.getItem(PREF_LADO)) || {}; } catch (e) { return {}; } })();
const guardarPrefLado = () => { try { localStorage.setItem(PREF_LADO, JSON.stringify(prefLado)); } catch (e) { /* sin almacenamiento */ } };

function alternarDoble(v, abrir = $(v + 'LadoPanel').hidden) {
  $(v + 'LadoPanel').hidden = !abrir;
  $(v + 'Divisor').hidden = !abrir;
  $(v + 'Lado').hidden = !abrir;
  $(v + 'BtnDoble').classList.toggle('activo', abrir);
  $(v + 'BtnDoble').innerHTML = abrir ? ICONO.cerrar + ' Ocultar columna' : ICONO.columnas + ' Doble columna';
  $(v + 'BtnColumna').setAttribute('aria-pressed', String(abrir));  // botón "Opciones" (sin la flecha)
  prefLado[v] = { ...prefLado[v], abierto: abrir };
  guardarPrefLado();
  pintarLado(v);
}

// Carga en la columna de ayuda lo elegido (sílabo UCSM de la sección o ejemplo oficial).
function pintarLado(v, guardar = false) {
  const cual = v === 'res' ? 'ejemplo' : $(v + 'Lado').value, frame = $(v + 'LadoFrame'), vacio = $(v + 'LadoVacio');
  if (guardar) { prefLado[v] = { ...prefLado[v], cual }; guardarPrefLado(); }
  if ($(v + 'LadoPanel').hidden) return;
  // Resultados: el ejemplo del documento que se edita (Excel -> ejemplo 3.2; Word -> Indicaciones 3.1 originales)
  const url = cual === 'ejemplo' ? (v === 'res' && $('resDocWord').classList.contains('activo')
              ? '/api/plantillas/RESULTADOS_INDICACIONES/vista?paginas=1' : `/api/plantillas/${VISORES[v].ejemplo}/vista`)
            : cual === 'subido' ? (seccionActual && cv && cv.cArchivoCv  // ?v=: otro archivo, otra dirección (no queda el anterior)
                ? `/api/secciones/${seccionActual}/cv/subido/vista?v=${encodeURIComponent((cv.cSha256Cv || '').slice(0, 12))}` : null)
            : (seccionActual ? rutaPdfUcsm : null);
  const aviso = cual === 'ejemplo' ? '' : !seccionActual ? 'Elige un curso arriba.'
              : cual === 'subido' ? (cv ? 'Este docente todavía no tiene un CV subido: usa «Subir CV» en la barra.' : 'Cargando…')
              : 'Este curso todavía no tiene sílabo UCSM: súbelo en la pestaña "Sílabo".';
  if (!url) { frame.style.display = 'none'; frame.dataset.url = ''; vacio.textContent = aviso; return; }
  if (frame.dataset.url === url) return;  // ya está cargado
  frame.dataset.url = url;
  frame.style.display = 'none';
  vacio.textContent = 'Cargando…';
  // Se pide antes de mostrarlo: si el archivo falta, se ve el aviso del servidor y no un error crudo.
  fetch(url).then(async (res) => {
    if (frame.dataset.url !== url) return;  // cambió mientras cargaba
    if (!res.ok) {
      const c = await res.json().catch(() => null);
      vacio.textContent = (c && c.detail) || 'No se pudo mostrar el documento.';
      frame.dataset.url = '';
      return;
    }
    if (frame.urlObjeto) URL.revokeObjectURL(frame.urlObjeto);
    frame.urlObjeto = URL.createObjectURL(await res.blob());
    frame.src = frame.urlObjeto;
    frame.style.display = '';
    vacio.textContent = '';
  }).catch(() => { vacio.textContent = 'No se pudo conectar con el servidor.'; frame.dataset.url = ''; });
}

function prepararDivisor(v) {
  const div = $(v + 'Divisor'), panel = $(v + 'LadoPanel'), cuerpo = div.parentElement;
  div.addEventListener('pointerdown', (e) => {
    e.preventDefault();
    div.setPointerCapture(e.pointerId);
    cuerpo.classList.add('arrastrando');
    const mover = (ev) => {
      const r = cuerpo.getBoundingClientRect();
      panel.style.flexBasis = Math.min(75, Math.max(20, (ev.clientX - r.left) / r.width * 100)).toFixed(1) + '%';
    };
    const soltar = () => {
      div.removeEventListener('pointermove', mover);
      cuerpo.classList.remove('arrastrando');
      prefLado[v] = { ...prefLado[v], ancho: panel.style.flexBasis };
      guardarPrefLado();
    };
    div.addEventListener('pointermove', mover);
    div.addEventListener('pointerup', soltar, { once: true });
  });
}

Object.keys(VISORES).forEach(v => {  // estado guardado de la doble columna
  const p = prefLado[v] || {};
  if (p.cual) $(v + 'Lado').value = p.cual;
  if (p.ancho) $(v + 'LadoPanel').style.flexBasis = p.ancho;
  prepararDivisor(v);
  if (p.abierto) alternarDoble(v, true);
});

// =================================================================== 5. formatos oficiales
// Los archivos de base/archivos con su nombre original (solo se muestran y descargan). Se ven
// desde el selector "Ver" de cada pestaña; aquí solo se leen para las pestañas de referencia.
let formatosOficiales = [];

async function cargarEstadoPlantillas() {
  try {
    formatosOficiales = await api('/api/plantillas');
    montarReferencias();
  } catch (e) { /* sin conexión: se deja como estaba */ }
}

window.addEventListener('DOMContentLoaded', cargarEstadoPlantillas);

// =================================================================== 6. sílabo UCSM
function mostrarPreviewUcsm() {
  const frame = $('silUcsmFrame'), vacio = $('silUcsmVacio'), url = rutaPdfUcsm;
  frame.style.display = 'none';
  vacio.style.display = '';
  if (!url) return;
  vacio.textContent = 'Cargando el PDF…';
  fetch(url).then(async (res) => {
    if (url !== rutaPdfUcsm) return;  // cambió de curso mientras cargaba
    if (!res.ok) {
      const c = await res.json().catch(() => null);
      vacio.textContent = (c && c.detail) || 'No se pudo mostrar el PDF.';
      return;
    }
    if (frame.urlObjeto) URL.revokeObjectURL(frame.urlObjeto);
    frame.urlObjeto = URL.createObjectURL(await res.blob());
    frame.src = frame.urlObjeto;
    frame.style.display = '';
    vacio.style.display = 'none';
  }).catch(() => { vacio.textContent = 'No se pudo conectar con el servidor.'; });
}

// No hace falta elegir sección: el servidor saca del PDF el curso, el docente y el periodo,
// crea lo que falte (sin duplicar) y devuelve la sección (nCodSec).
async function subirSilaboUcsm() {
  const input = $('silUcsmInput');
  if (!input.files.length) { mostrarMensaje('Elige un archivo PDF primero.', 'error'); return; }
  $('silUcsmAvisos').innerHTML = '<div class="msg">Leyendo el sílabo…</div>';
  try {
    const cuerpo = await subirArchivo('/api/silabo-ucsm', input.files[0]);
    input.value = '';
    await cargarSecciones();             // selecciona (y si es nueva, agrega) su sección
    await seleccionarSeccion(cuerpo.nCodSec);  // pone año y semestre de esa sección
    // mensaje y listado al final, para que las recargas de arriba no los borren
    const tipo = cuerpo.duplicado ? 'info' : 'ok';
    const extra = cuerpo.duplicado ? '' : ' Revisa la pestaña "Sílabo ABET" antes de guardar.';
    $('silUcsmAvisos').innerHTML = `<div class="msg ${tipo}">${cuerpo.mensaje}${extra}</div>`;
    mostrarMensaje(cuerpo.mensaje, tipo);
    mostrarDatosUcsm(cuerpo.datosUcsm, cuerpo.resumen, cuerpo.avisos,
                     cuerpo.duplicado ? cuerpo.silabo.dExtraidoUcsm : new Date().toISOString());
  } catch (e) {
    $('silUcsmAvisos').innerHTML = `<div class="msg error">No se pudo subir o leer el PDF: ${e.message}</div>`;
  }
}

// Listado de todo lo extraído del sílabo UCSM (Silabo.cDatosUcsm), debajo del PDF.
const FASE = { 1: 'Primera fase', 2: 'Segunda fase', 3: 'Tercera fase', 4: 'Cuarta fase' };
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uxLista = (items, ordenada = false) => items.length
  ? `<${ordenada ? 'ol' : 'ul'}>${items.map((i) => `<li>${esc(i)}</li>`).join('')}</${ordenada ? 'ol' : 'ul'}>` : '';

function uxBloque(titulo, n, html, abierto = false) {
  const cuenta = n === null ? '' : `<span class="ux-n">(${n})</span>`;
  return `<details${abierto ? ' open' : ''}><summary>${esc(titulo)}${cuenta}</summary>
            <div class="ux-cuerpo">${html || '<span class="ux-vacio">(no se encontró en el PDF)</span>'}</div></details>`;
}

function uxTabla(cabeceras, filas) {
  if (!filas.length) return '';
  return `<table><thead><tr>${cabeceras.map((c) => `<th>${esc(c)}</th>`).join('')}</tr></thead>
            <tbody>${filas.map((f) => `<tr>${f.map((c) => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
}

function uxActividad(a) {
  if (!a || !Object.keys(a).length) return '';
  const et = { denominacion: 'Denominación', proposito: 'Propósito', indicadores: 'Indicadores',
               beneficiarios: 'Beneficiarios', responsables: 'Responsables', cronograma: 'Cronograma' };
  return uxTabla(['Campo', 'Valor'], Object.entries(a).map(([k, v]) => [et[k] || k, v]));
}

function mostrarDatosUcsm(d, resumen, avisos, fecha) {
  const cont = $('ucsm-extraido');
  if (!cont) return;
  if (!d) { cont.innerHTML = ''; return; }
  const id = d.identificacion || {};
  const sem = id.semanales || {};
  const semt = id.semestrales || {};
  const filasId = [
    ['Facultad', id.facultad], ['Departamento académico', id.departamento], ['Escuela profesional', id.escuela],
    ['Nombre de la asignatura', id.nombre], ['Código de la asignatura', id.codigo],
    ['Plan de estudio', id.planEstudio], ['Semestre', id.semestre], ['Créditos', id.creditos],
    ['Fases', id.fases], ['Semanas', id.semanas], ['Resolución', id.resolucion],
    ['Horas semanales', Object.keys(sem).length
      ? `Teoría ${(sem.HTP ?? 0) + (sem.HTV ?? 0)}, práctica de aula ${(sem.PDA ?? 0) + (sem.HPV ?? 0)}, ` +
        `jefe de prácticas ${(sem.HJP ?? 0) + (sem.HJPV ?? 0)}` +
        ((sem.HTV || sem.HPV || sem.HJPV) ? ` (virtuales: ${(sem.HTV ?? 0) + (sem.HPV ?? 0) + (sem.HJPV ?? 0)})` : '') : '—'],
    ['Horas semestrales', Object.keys(semt).length
      ? `Teoría ${(semt.teoriaPresencial ?? 0) + (semt.teoriaVirtual ?? 0)}, ` +
        `práctica ${(semt.practicaPresencial ?? 0) + (semt.practicaVirtual ?? 0)}` : '—'],
    ['Prerrequisitos', (id.prerrequisitos || []).length
      ? id.prerrequisitos.map((p) => `${p.codigo} ${p.nombre}`).join(', ') : 'Ninguno'],
  ].filter(([, v]) => v !== undefined && v !== null && v !== '');
  const equiv = id.equivalencias || [];
  const res = d.resultadosAprendizaje || [];
  const cont6 = d.contenidos || [];
  const estr = d.estrategias || [];
  const ev = d.evaluacion || [];
  const bib = d.bibliografia || [];
  const doc = d.docentes || [];
  const nTemas = cont6.reduce((s, u) => s + (u.temas || []).length, 0);
  const porFase = (items, render) => {
    const grupos = {};
    items.forEach((i) => (grupos[i.fase] ??= []).push(i));
    return Object.keys(grupos).map((f) => `<b>${esc(FASE[f] || 'Fase ' + f)}</b>${render(grupos[f])}`).join('');
  };

  // Lo importante a la vista (qué revisar); el detalle completo, plegado en "Ver todo lo extraído".
  let html = `<div class="ux-cab"><h3>Datos extraídos del PDF</h3>
      <span class="ux-fecha">${fecha ? 'Extraído: ' + esc(new Date(fecha).toLocaleString()) : ''}</span></div>`;
  if (avisos && avisos.length) html += `<div class="ux-aviso"><b>Revisa antes de firmar</b>${uxLista(avisos)}</div>`;
  if (resumen && resumen.length) html += `<details class="ux-ok"><summary>Pasó al Sílabo ABET <span class="ux-n">(${resumen.length})</span></summary>${uxLista(resumen)}</details>`;
  html += '<details class="ux-todo"><summary>Ver todo lo extraído del PDF</summary><div class="ux-todo-cuerpo">';
  html += uxBloque('1. Identificación académica', null, uxTabla(['Dato', 'Valor'], filasId) +
    (equiv.length ? `<p><b>Equivalencias (${equiv.length})</b></p>` +
      uxTabla(['Código', 'Nombre'], equiv.map((e) => [e.codigo, e.nombre])) : ''));
  html += uxBloque('2. Sumilla', null, d.sumilla ? `<p>${esc(d.sumilla)}</p>` : '');
  html += uxBloque('3. Competencias del perfil de egreso', (d.competenciasPerfilEgreso || []).length,
    uxLista(d.competenciasPerfilEgreso || []));
  html += uxBloque('4. Competencias específicas', (d.competenciasEspecificas || []).length,
    uxLista(d.competenciasEspecificas || [], true));
  html += uxBloque('5. Resultados de aprendizaje', res.length,
    uxTabla(['Fase', 'Tipo', 'Aprendizaje'], res.map((r) => [FASE[r.fase] || r.fase, r.tipo, r.aprendizaje])));
  html += uxBloque('6. Contenidos', `${cont6.length} unidades, ${nTemas} temas`,
    cont6.map((u) => `<b>${esc(FASE[u.fase] || '')} — ${esc(u.titulo)}</b>${uxLista(u.temas || [], true)}`).join(''));
  html += uxBloque('7. Estrategias didácticas', estr.length,
    porFase(estr, (g) => uxLista(g.map((e) => `${e.numero}. ${e.estrategia}`))));
  html += uxBloque('8. Evaluación de aprendizajes', ev.length,
    uxTabla(['Fase', 'Tipo', 'Evaluación', 'Evidencia', 'Se califica con'],
      ev.map((e) => [FASE[e.fase] || e.fase, e.tipo, e.evaluacion, e.evidencia, e.instrumento || '—'])));
  html += uxBloque('9. Investigación formativa y responsabilidad social', null,
    (uxActividad(d.investigacionFormativa) ? '<p><b>Investigación formativa</b></p>' + uxActividad(d.investigacionFormativa) : '') +
    (uxActividad(d.responsabilidadSocial) ? '<p><b>Responsabilidad universitaria</b></p>' + uxActividad(d.responsabilidadSocial) : ''));
  html += uxBloque('10. Bibliografía', bib.length, uxLista(bib.map((b) => b.referencia), true));
  html += uxBloque('Docentes y jefes de práctica', doc.length,
    uxTabla(['Nombre', 'Rol', 'Categoría', 'Correo', 'Ambiente'],
      doc.map((x) => [x.nombre, x.rol || '', x.categoria, (x.email || '').replace(/\s+/g, ''), x.ambiente])));
  html += '</div></details>';
  cont.innerHTML = html;
}

// Al elegir una sección: trae lo ya guardado en la base (sin volver a subir el PDF).
async function cargarDatosUcsm(nCodSec) {
  const cont = $('ucsm-extraido');
  if (!cont) return;
  cont.innerHTML = '';
  if (!nCodSec) return;
  try {
    const r = await fetch(`/api/secciones/${nCodSec}/silabo/ucsm`);
    if (!r.ok) return;  // 404 = la sección aún no tiene sílabo UCSM
    const fila = await r.json();
    mostrarDatosUcsm(fila.cDatosUcsm, fila.resumen, fila.avisos, fila.dExtraidoUcsm);
  } catch (e) {
    cont.innerHTML = `<div class="ux-aviso">No se pudieron leer los datos UCSM: ${esc(e.message)}</div>`;
  }
}

// =================================================================== 7. mejoras (doc 04)
// Las EJECUTADAS se editan en el Word (un bloque por mejora; el formato trae 2). Las PROPUESTAS
// (no salen en este Word), el prompt de la IA y los detalles de cada mejora (tipo, número,
// evidencia, origen) van en el cajón plegable "IA y propuestas". La cabecera (curso, horas,
// docente, fecha) sale del sílabo: en el Word va llena y no se edita aquí.
let mejoras = [];   // {nCodMej?, nNumero, cTipo, cDescripcion, cCausa, cResultado, cAporte, ..., sucia}
let mejSel = null;  // mejora cuyos detalles se ven en el cajón

const porNumero = (a, b) => (a.nNumero || 0) - (b.nNumero || 0);
const ejecutadas = () => mejoras.filter(m => m.cTipo === 'EJECUTADA').sort(porNumero);
const propuestasMej = () => mejoras.filter(m => m.cTipo === 'PROPUESTA').sort(porNumero);
const siguienteNumero = (tipo) => Math.max(0, ...mejoras.filter(m => m.cTipo === tipo).map(m => m.nNumero || 0)) + 1;
const etiquetaMej = (m) => `MEJ${dos(m.nNumero || 0)}`;
const mejoraVacia = (m) => !m.nCodMej && !['cDescripcion', 'cCausa', 'cResultado', 'cAporte', 'cOtroAporte']
  .some(c => (m[c] || '').trim());

// El formato trae 2 bloques: siempre hay al menos 2 EJECUTADAS en pantalla (las vacías no se guardan).
function rellenarBloques() {
  while (ejecutadas().length < 2) mejoras.push({ nNumero: siguienteNumero('EJECUTADA'), cTipo: 'EJECUTADA', sucia: false });
}

function marcarEstadoMej() {
  const n = mejoras.filter(m => m.sucia && !mejoraVacia(m)).length;
  $('mejEstado').textContent = n ? `Sin guardar (${n})` : (seccionActual ? 'Guardado' : '');
  $('mejEstado').classList.toggle('sucio', n > 0);
}
function marcarMejSucia(m) {
  m.sucia = true;
  marcarEstadoMej();
}

async function cargarCatalogoSO() {
  if (resultadosEstudiante.length) return;
  resultadosEstudiante = await api('/api/catalogos/resultados-estudiante');
}

// Al cambiar de sección: contexto, mejoras, prompt y Word editable.
async function cargarPestanaMejoras() {
  const ctx = secciones.find(s => s.nCodSec === seccionActual);
  const contexto = ctx ? `${ctx.cNomCur} · ${ctx.cNombreDocente} · ${ctx.cPeriodo}` : '';
  $('contextoMejoras').textContent = contexto;
  $('contextoMejoras').title = contexto;
  actualizarSelectorArchivos('mej', 'editable');
  mejSel = null;
  try {
    await Promise.all([cargarCatalogoSO(), cargarPrompt()]);
    mejoras = (await api(`/api/secciones/${seccionActual}/mejoras`)).map(m => ({ ...m, sucia: false }));
  } catch (e) {
    mejoras = [];
    mostrarMensaje('No se pudieron cargar las mejoras: ' + e.message, 'error');
  }
  rellenarBloques();
  marcarEstadoMej();
  pintarCajon();
  verEditable('mej');
}

// ---------- Word editable: cada marca ⟦mej:<bloque>:<campo>⟧ -> su campo
const CAMPOS_MEJ = { desc: ['cDescripcion', 'Mejora o cambio realizado'], causa: ['cCausa', 'Causas que la sustentaron'],
                     res: ['cResultado', 'Resultados obtenidos'] };
let bloquesDoc = [];  // por bloque: {desc, causa, res} (para enfocar)

function montarMejoras(doc) {
  const lista = ejecutadas();
  bloquesDoc = lista.map(() => ({}));
  reemplazarMarcas(doc, (clave) => {
    const [, i, campo, so] = clave.split(':');
    const n = Number(i), m = lista[n];
    if (!m) return { el: doc.createTextNode('') };
    if (campo === 'num') return { el: numeroBloque(doc, m, n), bloque: true };
    if (CAMPOS_MEJ[campo]) {
      const [c, ph] = CAMPOS_MEJ[campo];
      const el = editable(doc, { valor: m[c], ph, multilinea: true, alCambiar: (v) => { m[c] = v || null; marcarMejSucia(m); } });
      bloquesDoc[n][campo] = el;
      return { el, bloque: true };
    }
    if (campo === 'so') return { el: casillaX(doc, m, so) };
    if (campo === 'otro') {
      return { el: editable(doc, { valor: m.cOtroAporte, ph: '(otro aporte)',
                                   alCambiar: (v) => { m.cOtroAporte = v || null; marcarMejSucia(m); } }) };
    }
    return null;
  });
}

// Celda "N°": número del bloque + sus botones, en el margen de la hoja (fuera de la tabla):
// IA (la IA redacta la mejora con el prompt) · ⋯ (ver el prompt de la IA) · × (eliminar la mejora).
function numeroBloque(doc, m, n) {
  const div = doc.createElement('div');
  div.append(`${n + 1}`);
  const acciones = doc.createElement('div');
  acciones.className = 'acciones';
  const ia = botonUi(doc, 'IA', `Usar la IA en la mejora ${n + 1} (con el prompt; lo escrito en "Mejora" va como idea)`,
                     () => rehacerConIA(m, ia), 'ia');
  const prompt = botonUi(doc, '', 'Ver el prompt de la IA', () => verPrompt(), 'prompt');
  prompt.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="5" cy="12" r="1.3"/><circle cx="12" cy="12" r="1.3"/><circle cx="19" cy="12" r="1.3"/></svg>';
  prompt.setAttribute('aria-label', 'Ver el prompt de la IA');
  const borrar = botonUi(doc, '', `Eliminar la mejora ${n + 1}`, () => eliminarMejora(m), 'borrar');
  borrar.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';
  borrar.setAttribute('aria-label', `Eliminar la mejora ${n + 1}`);
  acciones.append(ia, prompt, borrar);
  div.append(acciones);
  return div;
}

// Celda de Student Outcome: clic pone / quita la X (cAporte = '1,4a,7').
function casillaX(doc, m, cod) {
  const x = doc.createElement('span');
  x.className = 'ed-x';
  x.title = 'Clic para marcar o desmarcar el aporte';
  const marcados = () => new Set((m.cAporte || '').split(',').filter(Boolean));
  const pintar = () => { x.textContent = marcados().has(cod) ? 'X' : ''; };
  x.addEventListener('click', () => {
    const s = marcados();
    if (s.has(cod)) s.delete(cod); else s.add(cod);
    const orden = resultadosEstudiante.map(r => r.cod);
    m.cAporte = [...s].sort((a, b) => orden.indexOf(a) - orden.indexOf(b)).join(',') || null;
    pintar();
    marcarMejSucia(m);
  });
  pintar();
  return x;
}

// Vuelve a armar el Word (cambió la cantidad de bloques o lo llenó la IA) sin perder la posición.
const rearmarMejoras = (alTerminar) => {
  if (VISORES.mej.vista === 'editable' && $('panel-mejoras').classList.contains('activo')) mostrarEditable('mej', true, alTerminar);
  else VISORES.mej.pendiente = true;
};

function agregarMejora(tipo) {
  if (!seccionActual) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  const m = { nNumero: siguienteNumero(tipo), cTipo: tipo, sucia: false };
  mejoras.push(m);
  if (tipo === 'PROPUESTA') {
    abrirCajon(true);
    pintarPropuestas();
    $('mejPropuestas').lastElementChild?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return;
  }
  const idx = ejecutadas().indexOf(m);
  rearmarMejoras(() => {
    const el = bloquesDoc[idx]?.desc;
    if (el) { el.scrollIntoView({ block: 'center' }); el.focus(); }
  });
}

// Nueva -> POST (agrega o actualiza por número y tipo); ya guardada -> PUT por nCodMej.
async function guardarUna(m) {
  const cuerpo = { nNumero: m.nNumero, cTipo: m.cTipo, cDescripcion: (m.cDescripcion || '').trim(), cCausa: m.cCausa || null,
                   cResultado: m.cResultado || null, cAporte: m.cAporte || null, cOtroAporte: m.cOtroAporte || null,
                   cRutaEvidencia: m.cRutaEvidencia || null, nCodMejOrigen: m.nCodMejOrigen || null,
                   cSugeridoIA: m.cSugeridoIA || null };
  const fila = m.nCodMej ? await enviarJson('PUT', `/api/mejoras/${m.nCodMej}`, cuerpo)
                         : await enviarJson('POST', `/api/secciones/${seccionActual}/mejoras`, cuerpo);
  Object.assign(m, fila, { sucia: false });  // mismo objeto: los campos del Word siguen enlazados
}

async function guardarMejoras() {
  if (!seccionActual) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  // Primero las ya guardadas (PUT por código) y luego las nuevas (POST, que busca por número y tipo):
  // así una renumerada (p.ej. la 2 que pasó a ser la 1) no choca con una nueva que tomó su número.
  const pendientes = mejoras.filter(m => m.sucia && !mejoraVacia(m))
    .sort((a, b) => Number(!!b.nCodMej) - Number(!!a.nCodMej));
  if (!pendientes.length) { mostrarMensaje('No hay cambios sin guardar.', 'info'); return; }
  const boton = $('mejGuardar');
  boton.disabled = true;
  const errores = [];
  for (const m of pendientes) {
    try { await guardarUna(m); } catch (e) { errores.push(`${etiquetaMej(m)} ${m.cTipo}: ${e.message}`); }
  }
  boton.disabled = false;
  marcarEstadoMej();
  pintarCajon();
  if (errores.length) mostrarMensaje('No se pudieron guardar: ' + errores.join(' · '), 'error');
  else mostrarMensaje('Mejoras guardadas.', 'ok');
}

// Posición que se ve en el Word (1, 2, 3…), que tras renumerar coincide con nNumero.
const posicionMej = (m) => mejoras.filter(x => x.cTipo === m.cTipo).sort(porNumero).indexOf(m) + 1;

// Tras eliminar, las que quedan se renumeran 1, 2, 3… (si se elimina la 1, la 2 pasa a ser la 1).
// Las ya guardadas y sin cambios se guardan al momento con su nuevo número; las que tienen cambios
// quedan "Sin guardar" y toman el número nuevo al pulsar Guardar.
async function renumerarMejoras(tipo) {
  const lista = mejoras.filter(x => x.cTipo === tipo).sort(porNumero);
  for (const [i, x] of lista.entries()) {
    if (x.nNumero === i + 1) continue;
    x.nNumero = i + 1;
    if (x.nCodMej && !x.sucia) await guardarUna(x);
    else if (!mejoraVacia(x)) x.sucia = true;
  }
}

async function eliminarMejora(m) {
  if (!confirm(`¿Eliminar la mejora ${posicionMej(m)}?` + (m.nCodMej ? ' Se borra de la base de datos.' : ''))) return;
  try {
    if (m.nCodMej) await api(`/api/mejoras/${m.nCodMej}`, { method: 'DELETE' });
    mejoras.splice(mejoras.indexOf(m), 1);
    if (mejSel === m) mejSel = null;
    await renumerarMejoras(m.cTipo);
    rellenarBloques();
    marcarEstadoMej();
    pintarCajon();
    if (m.cTipo === 'EJECUTADA') rearmarMejoras();
    if (m.nCodMej) mostrarMensaje('Mejora eliminada.', 'ok');
  } catch (e) { mostrarMensaje('No se pudo eliminar: ' + e.message, 'error'); }
}

// IA en una mejora: usa el prompt de la IA (el que se ve y edita con ⋯) y llena mejora, causa,
// resultado y aporte (no guarda). El prompt devuelve 2 propuestas: la 1 va a la mejora 1, la 2 a la
// mejora 2, y así. Lo escrito en "Mejora" se agrega al prompt como idea de partida.
async function rehacerConIA(m, boton) {
  const texto = boton.textContent, pos = posicionMej(m);
  boton.disabled = true;
  boton.textContent = '…';
  mostrarMensaje(`Consultando a la IA para la mejora ${pos} (puede tardar unos segundos)…`, 'info');
  try {
    let prompt = $('mejPromptIA').value.trim();
    if (prompt && (m.cDescripcion || '').trim()) {
      prompt += `\n\nIDEA DEL DOCENTE PARA ESTA MEJORA (tómala como punto de partida y redáctala bien; ` +
                `si no tiene sentido, ignórala):\n"${m.cDescripcion.trim()}"`;
    }
    const r = await enviarJson('POST', `/api/secciones/${seccionActual}/mejoras/ia/propuestas`, { cPrompt: prompt || null });
    const fila = r.propuestas[(pos - 1) % r.propuestas.length];
    Object.assign(m, { cDescripcion: fila.cDescripcion, cCausa: fila.cCausa,
                       cResultado: m.cTipo === 'EJECUTADA' ? fila.cResultado : null,
                       cAporte: fila.cAporte, cSugeridoIA: fila });
    marcarMejSucia(m);
    mostrarMensaje(`Mejora ${pos} generada por IA: revísala y pulsa Guardar.`, 'ok');
    if (m.cTipo === 'EJECUTADA') rearmarMejoras(); else pintarPropuestas();
  } catch (e) {
    console.error(e);
    mostrarMensaje('La IA no pudo generar la mejora: ' + e.message, 'error');
  } finally { boton.disabled = false; boton.textContent = texto; }
}

// IA con el prompt del cajón: 2 propuestas -> MEJ01 y MEJ02 del tipo elegido
// (si ya existen se reemplazan sus textos en pantalla; nada se guarda hasta pulsar Guardar).
async function generarPropuestasIA() {
  if (!seccionActual) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  const tipo = $('mejTipoIA').value, boton = $('mejBotonIA'), estado = $('mejEstadoIA');
  const conTexto = mejoras.filter(m => m.cTipo === tipo && [1, 2].includes(m.nNumero) && m.cDescripcion);
  if (conTexto.length && !confirm(`Se reemplazarán en pantalla los textos de ${conTexto.map(etiquetaMej).join(' y ')} ` +
      `(${tipo}). No se guarda nada hasta que pulses Guardar. ¿Continuar?`)) return;
  boton.disabled = true; boton.textContent = 'Generando...';
  estado.style.color = 'var(--texto-2)'; estado.textContent = 'Consultando a la IA (puede tardar unos segundos)...';
  try {
    const r = await enviarJson('POST', `/api/secciones/${seccionActual}/mejoras/ia/propuestas`,
                               { cPrompt: $('mejPromptIA').value });
    r.propuestas.slice(0, 2).forEach((p, k) => {
      let m = mejoras.find(x => x.cTipo === tipo && x.nNumero === k + 1);
      if (!m) { m = { nNumero: k + 1, cTipo: tipo }; mejoras.push(m); }
      Object.assign(m, { cDescripcion: p.cDescripcion, cCausa: p.cCausa,
                         cResultado: tipo === 'EJECUTADA' ? p.cResultado : null,
                         cAporte: p.cAporte, cSugeridoIA: p, sucia: true });
    });
    rellenarBloques();
    marcarEstadoMej();
    pintarCajon();
    if (tipo === 'EJECUTADA') rearmarMejoras();
    estado.style.color = 'var(--ok)';
    estado.textContent = `${Math.min(2, r.propuestas.length)} mejora(s) generadas` +
      (tipo === 'EJECUTADA' ? ' en el Word' : ' abajo') + ': revísalas y pulsa "Guardar".';
  } catch (e) {
    console.error(e);
    estado.style.color = 'var(--error)'; estado.textContent = 'La IA no pudo generar las mejoras: ' + e.message;
  } finally { boton.disabled = false; boton.textContent = 'Generar 2 mejoras con IA'; }
}

// ---------- cajón "IA y propuestas"
function abrirCajon(abrir = $('mejCajon').hidden) {
  $('mejCajon').hidden = !abrir;
  $('mejBotonCajon').classList.toggle('activo', abrir);
  setTimeout(() => $('mejDocFrame').contentWindow?.dispatchEvent(new Event('resize')), 0);  // reajusta la hoja
}

function pintarCajon() {
  pintarDetalles();
  pintarPropuestas();
}

// "⋯" de cada mejora: abre el cajón con el prompt de la IA.
function verPrompt() {
  abrirCajon(true);
  $('mejCajon').scrollTop = 0;
}

function verDetalles(m) {
  mejSel = m;
  abrirCajon(true);
  pintarDetalles();
  $('mejCajon').scrollTop = 0;
}

// Detalles de la mejora elegida con "⋯": lo que no está en el Word (tipo, número, evidencia, origen).
function pintarDetalles() {
  const cont = $('mejDetalles');
  const m = mejSel && mejoras.includes(mejSel) ? mejSel : null;
  if (!m) { cont.innerHTML = ''; return; }
  cont.innerHTML = `<div class="detalle-mej">
      <div class="cab"><span>${etiquetaMej(m)} · detalles${m.nCodMej ? ` <small>(${esc(m.nCodMej)})</small>` : ''}</span>
        <button type="button" class="icono" title="Cerrar detalles" aria-label="Cerrar detalles" onclick="mejSel=null;pintarDetalles()">${ICONO.cerrar}</button></div>
      <div class="fila"><label>Tipo</label><select class="d-tipo"><option value="EJECUTADA">EJECUTADA</option><option value="PROPUESTA">PROPUESTA</option></select></div>
      <div class="fila"><label>Número (MEJ0x)</label><input class="d-num" type="number" min="1" max="99"></div>
      <div class="fila"><label>Ruta evidencia</label><input class="d-evid" type="text" placeholder="Solo EJECUTADA, p.ej. EVIDENCIA_MEJ01_..._2025_PAR.pdf"></div>
      <div class="fila"><label>Mejora origen</label><input class="d-origen" type="text" placeholder="opcional: código de la PROPUESTA que ejecuta"></div>
    </div>`;
  const q = (s) => cont.querySelector(s);
  q('.d-tipo').value = m.cTipo;
  q('.d-num').value = m.nNumero ?? '';
  q('.d-evid').value = m.cRutaEvidencia || '';
  q('.d-origen').value = m.nCodMejOrigen || '';
  q('.d-tipo').addEventListener('change', (e) => {  // pasa al Word o al cajón con el siguiente número libre
    m.cTipo = e.target.value;
    m.nNumero = siguienteNumero(m.cTipo);
    if (m.cTipo === 'PROPUESTA') m.cResultado = null;
    marcarMejSucia(m);
    rellenarBloques();
    pintarCajon();
    rearmarMejoras();
  });
  q('.d-num').addEventListener('change', (e) => {
    m.nNumero = Number(e.target.value) || null;
    marcarMejSucia(m);
    pintarDetalles();
    if (m.cTipo === 'EJECUTADA') rearmarMejoras(); else pintarPropuestas();
  });
  q('.d-evid').addEventListener('input', (e) => { m.cRutaEvidencia = e.target.value.trim() || null; marcarMejSucia(m); });
  q('.d-origen').addEventListener('input', (e) => { m.nCodMejOrigen = e.target.value.trim() || null; marcarMejSucia(m); });
}

// Propuestas (PROPUESTA): tarjetas en el cajón, enlazadas a `mejoras` igual que el Word.
function pintarPropuestas() {
  const cont = $('mejPropuestas');
  const lista = propuestasMej();
  if (!lista.length) { cont.innerHTML = '<p class="leyenda">Sin propuestas.</p>'; return; }
  cont.innerHTML = '';
  lista.forEach(m => {
    const card = document.createElement('div');
    card.className = 'mej-card' + (m.sucia ? ' sucia' : '');
    card.innerHTML = `<div class="mej-cab"><span>${etiquetaMej(m)} · PROPUESTA</span>
        <span class="mej-estado">${m.sucia ? 'Sin guardar' : 'Guardada'}</span></div>
      <textarea class="p-desc campo-ia" rows="2" placeholder="Mejora o cambio propuesto"></textarea>
      <textarea class="p-causa campo-ia" rows="2" placeholder="Causas que la sustentan" style="margin-top:6px"></textarea>
      <div class="chips campo-ia" style="margin-top:6px">${resultadosEstudiante.map(r =>
        `<label title="${esc(r.nombre)}"><input type="checkbox" value="${esc(r.cod)}"> ${esc(r.etiqueta)}</label>`).join('')}</div>
      <div class="botones">
        <button type="button" class="secundario p-ia">IA</button>
        <button type="button" class="secundario p-det">Detalles</button>
        <button type="button" class="secundario p-del">Eliminar</button>
      </div>`;
    const q = (s) => card.querySelector(s);
    const sucia = () => { marcarMejSucia(m); card.classList.add('sucia'); q('.mej-estado').textContent = 'Sin guardar'; };
    q('.p-desc').value = m.cDescripcion || '';
    q('.p-causa').value = m.cCausa || '';
    q('.p-desc').addEventListener('input', (e) => { m.cDescripcion = e.target.value || null; sucia(); });
    q('.p-causa').addEventListener('input', (e) => { m.cCausa = e.target.value || null; sucia(); });
    const codigos = (m.cAporte || '').split(',');
    card.querySelectorAll('.chips input').forEach(ch => {
      ch.checked = codigos.includes(ch.value);
      ch.addEventListener('change', () => {
        m.cAporte = [...card.querySelectorAll('.chips input:checked')].map(c => c.value).join(',') || null;
        sucia();
      });
    });
    q('.p-ia').addEventListener('click', (e) => rehacerConIA(m, e.target));
    q('.p-det').addEventListener('click', () => verDetalles(m));
    q('.p-del').addEventListener('click', () => eliminarMejora(m));
    cont.appendChild(card);
  });
}

// ---------- prompt de la IA: el txt de la columna PROMPT de la sección (base/txt/prompts/).
// Se edita en el cajón y "Guardar prompt" lo escribe en ese txt (lo comparten las secciones con el mismo archivo).
async function cargarPrompt() {
  const r = await api(`/api/secciones/${seccionActual}/mejoras/prompt`);
  $('mejPromptIA').value = r.prompt || '';
  marcarPrompt(false);
}
function marcarPrompt(sucio) {
  $('mejPromptEstado').textContent = sucio ? '· sin guardar' : '';
  $('mejPromptEstado').classList.toggle('sucio', sucio);
}
async function guardarPrompt() {
  if (!seccionActual) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  try {
    const r = await enviarJson('PUT', `/api/secciones/${seccionActual}/mejoras/prompt`, { cPrompt: $('mejPromptIA').value });
    marcarPrompt(false);
    mostrarMensaje(`Prompt guardado en base/txt/prompts/${r.archivo}` +
                   (r.secciones > 1 ? ` (lo usan ${r.secciones} secciones).` : '.'), 'ok');
  } catch (e) { mostrarMensaje('No se pudo guardar el prompt: ' + e.message, 'error'); }
}
async function restaurarPrompt() {
  if (!confirm('¿Reemplazar el texto por el prompt original del sistema? No se guarda hasta que pulses "Guardar prompt".')) return;
  $('mejPromptIA').value = (await api('/api/mejoras/prompt/sistema')).prompt;
  marcarPrompt(true);
}

// =================================================================== 8. currículum (doc 02: CV ABET del docente)
// El CV es del docente de la sección y hay uno por año (lo pide el Manual de nomenclatura): sirve
// para todos sus cursos de ese año. Si el año no tiene CV todavía, el servidor trae el del último año
// guardado. Cada celda del formato es una lista de viñetas: Enter = otra viñeta, Shift+Enter = otra
// línea en la misma viñeta, Retroceso en una viñeta vacía la quita; pegar varias líneas = varias viñetas.
let cv = null, cvSucio = false;
const CV_FILAS = {  // ayuda gris de cada fila (dice qué va y en qué orden, como en los CV aprobados)
  aGrados: 'Grado, universidad, ciudad, país, año',
  aTitulos: 'Título profesional, año',
  aColegiatura: 'Colegio de Ingenieros del Perú, CIP N° …',
  aExpAcademica: 'Cargo, facultad, universidad, ciudad, país, años',
  aExpProfesional: 'Cargo, empresa, ciudad, país, años',
  aOrganizaciones: 'Organización profesional de la que es miembro',
  aPremios: 'Premio o reconocimiento, institución, lugar, año',
  aOtrasAcademicas: 'Comisión o actividad académica, universidad, años',
  aPublicaciones: 'Título de la publicación. Revista o congreso, año. DOI',
  aCongresos: 'Curso, congreso o conferencia, institución, lugar, año',
  aOtras: 'Otra actividad',
  aIdiomas: 'Idioma. Nivel',
};

function marcarCv(sucio) {
  cvSucio = sucio;
  const estado = sucio ? 'Sin guardar' : !cv ? '' : cv.bGuardado ? 'Guardado'
               : cv.nAnioOrigen ? `Copiado del CV ${cv.nAnioOrigen}` : 'Nuevo';
  $('cvEstado').textContent = estado;
  $('cvEstado').classList.toggle('sucio', sucio);
  $('cvEstado').title = !sucio && cv && !cv.bGuardado
    ? `Todavía no se guardó el CV ${cv.nAnio} de este docente: revísalo y pulsa Guardar.` : '';
}

async function cargarCv() {
  const sid = seccionActual, ctx = secciones.find(s => s.nCodSec === sid);
  cv = null;
  marcarCv(false);
  mostrarCvExtraido(null);
  if (!sid) return;
  $('contextoCv').textContent = ctx ? `CV ${ctx.nAnio} · ${ctx.cNombreDocente}` : '';
  actualizarSelectorArchivos('cv', 'editable');
  try {
    const r = await api(`/api/secciones/${sid}/cv`);
    if (sid !== seccionActual) return;
    cv = r;
  } catch (e) {
    if (sid === seccionActual) mostrarVisor('cv', 'vacio', esc('No se pudo cargar el currículum: ' + e.message));
    return;
  }
  marcarCv(false);
  verEditable('cv');
  pintarLado('cv');  // "CV subido" al lado: el de este docente
  cargarCvExtraido(sid);
}

// Cambia cada marca ⟦cv:campo⟧ del formato por su campo: el nombre o la lista de viñetas de la celda.
function montarCv(doc) {
  if (!cv) return;
  const cambio = () => marcarCv(true);
  reemplazarMarcas(doc, (clave) => {
    const [grupo, campo] = clave.split(':');
    if (grupo !== 'cv') return null;
    if (campo === 'cNombre') {
      return { el: editable(doc, { valor: cv.cNombre, ph: 'Nombres y apellidos',
                                   alCambiar: (v) => { cv.cNombre = v; cambio(); } }) };
    }
    if (campo === 'aEnlaces') return { el: listaEnlacesCv(doc, cambio), bloque: true };
    if (CV_FILAS[campo]) return { el: listaCv(doc, campo, cambio), bloque: true };
    return null;
  });
}

// Posición del cursor (en caracteres) dentro de un campo editable.
function posicionCursor(el) {
  const sel = el.ownerDocument.getSelection();
  if (!sel.rangeCount) return 0;
  const r = sel.getRangeAt(0), antes = r.cloneRange();
  antes.selectNodeContents(el);
  antes.setEnd(r.startContainer, r.startOffset);
  return antes.toString().length;
}
function cursorEn(el, pos) {
  const doc = el.ownerDocument, recorrido = doc.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  for (let n = recorrido.nextNode(); n; n = recorrido.nextNode()) {
    if (pos <= n.length) {
      const r = doc.createRange();
      r.setStart(n, pos);
      r.collapse(true);
      doc.getSelection().removeAllRanges();
      doc.getSelection().addRange(r);
      return;
    }
    pos -= n.length;
  }
  cursorAlFinal(el);
}
// Líneas pegadas -> viñetas (sin los "•", "-", "" o "o" con que venían de Word o de un PDF).
const lineasPegadas = (t) => t.replace(/\r/g, '').split('\n')
  .map(l => l.replace(/^\s*(?:[•·▪◦●○■\-–*\uf0b7\uf0a7]|o(?=\s))\s*/u, '').trim()).filter(Boolean);

// Una celda del CV: lista de viñetas (siempre al menos una, vacía, para escribir).
function listaCv(doc, campo, cambio) {
  const lista = cv[campo];
  const cfg = {
    lista, clase: 'cv', agregar: '', tituloAgregar: 'Agregar otra viñeta (o Enter al final de la última)',
    nuevo: () => '', alPintar: (l) => { if (!l.length) l.push(''); },
    item: (l, i, k, repintar) => {
      const vin = doc.createElement('span');
      vin.className = 'vin';
      vin.textContent = '•';
      const campoTexto = editable(doc, { valor: l[i], ph: k === 0 ? CV_FILAS[campo] : '', multilinea: true,
        alCambiar: (v) => { l[i] = v; cambio(); },
        alPegar: (t) => {
          const lineas = lineasPegadas(t);
          if (lineas.length < 2) return false;
          const pos = posicionCursor(campoTexto), texto = l[i] || '';
          const resto = texto.slice(pos);
          l[i] = texto.slice(0, pos) + lineas[0];
          l.splice(i + 1, 0, ...lineas.slice(1, -1), lineas[lineas.length - 1] + resto);
          cambio();
          repintar(i + lineas.length - 1, true);
          return true;
        } });
      campoTexto.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey) {
          // Enter: el texto que sigue al cursor pasa a una viñeta nueva
          e.preventDefault();
          const pos = posicionCursor(campoTexto), texto = l[i] || '';
          l[i] = texto.slice(0, pos).replace(/\s+$/, '');
          l.splice(i + 1, 0, texto.slice(pos).replace(/^\s+/, ''));
          cambio();
          repintar(i + 1);
        } else if (e.key === 'Backspace' && i > 0 && posicionCursor(campoTexto) === 0
                   && !campoTexto.ownerDocument.getSelection().toString()) {
          // Retroceso al comienzo: la viñeta se une a la anterior
          e.preventDefault();
          const anterior = l[i - 1] || '', actual = l[i] || '';
          const espacio = anterior && actual && !/\s$/.test(anterior) && !/^\s/.test(actual) ? ' ' : '';
          const union = anterior.length + espacio.length;
          l[i - 1] = anterior + espacio + actual;
          l.splice(i, 1);
          cambio();
          repintar(i - 1);
          const ed = doc.querySelector(`.lista.cv[data-cv="${campo}"] > .item[data-i="${i - 1}"] .ed`);
          if (ed) cursorEn(ed, union);
        }
      });
      return [vin, campoTexto];
    },
  };
  const cont = listaEditable(doc, cfg, cambio);
  cont.dataset.cv = campo;  // para ubicar la lista desde las teclas
  return cont;
}

// Enlaces: rubro en negrita (ORCID, LinkedIn…) y su dirección.
function listaEnlacesCv(doc, cambio) {
  const lista = cv.aEnlaces;
  return listaEditable(doc, {
    lista, clase: 'cv cv-enlaces', agregar: '', tituloAgregar: 'Agregar otro enlace',
    nuevo: () => ({ etiqueta: '', valor: '' }), alPintar: (l) => { if (!l.length) l.push({ etiqueta: '', valor: '' }); },
    item: (l, i, k, repintar) => {
      const vin = doc.createElement('span');
      vin.className = 'vin';
      vin.textContent = '•';
      const etq = editable(doc, { valor: l[i].etiqueta, ph: 'Rubro', alCambiar: (v) => { l[i].etiqueta = v; cambio(); } });
      etq.classList.add('etq');
      const valor = editable(doc, { valor: l[i].valor, ph: 'Dirección o código',
                                    alCambiar: (v) => { l[i].valor = v; cambio(); } });
      etq.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); valor.focus(); } });
      valor.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          l.splice(i + 1, 0, { etiqueta: '', valor: '' });
          cambio();
          repintar(i + 1);
        }
      });
      const dosPuntos = doc.createElement('b');
      dosPuntos.textContent = ': ';
      return [vin, etq, dosPuntos, valor];
    },
  }, cambio);
}

async function guardarCv() {
  if (!seccionActual || !cv) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  const boton = $('cvGuardar'), sid = seccionActual;
  const datos = { cNombre: (cv.cNombre || '').trim() || null,
                  aEnlaces: cv.aEnlaces.map(e => ({ etiqueta: (e.etiqueta || '').trim(), valor: (e.valor || '').trim() }))
                                     .filter(e => e.etiqueta || e.valor) };
  Object.keys(CV_FILAS).forEach(c => { datos[c] = cv[c].map(t => (t || '').trim()).filter(Boolean); });
  boton.disabled = true;
  try {
    const r = await enviarJson('PUT', `/api/secciones/${sid}/cv`, datos);
    if (sid === seccionActual) {
      // se conservan las viñetas vacías que se ven (el servidor guarda solo las escritas)
      cv.bGuardado = r.bGuardado;
      cv.nAnioOrigen = r.nAnioOrigen;
      marcarCv(false);
    }
    mostrarMensaje(`Currículum ${r.nAnio} guardado (sirve para todos los cursos del docente ese año).`, 'ok');
  } catch (e) { mostrarMensaje('No se pudo guardar el currículum: ' + e.message, 'error'); }
  finally { boton.disabled = false; }
}

// "Descargar Word" con cambios sin guardar: primero se guardan (si no, bajaría el CV anterior).
$('cvDescargarWord').addEventListener('click', async (e) => {
  if (!cvSucio) return;
  e.preventDefault();
  await guardarCv();
  if (!cvSucio) location.href = $('cvDescargarWord').href;
});

// ---------- CV subido: el docente sube su CV (PDF o Word); el servidor extrae todo
// (documentos/cv_subido.py), guarda el archivo y llena las filas del CV ABET que el CV trae (las demás
// quedan igual). Mismo archivo otra vez: solo se actualizan las filas que no se editaron. Al lado se
// ve el CV subido y arriba del Word, plegado, lo extraído (qué revisar y todo lo leído).
$('cvSubirInput').addEventListener('change', subirCv);

async function subirCv() {
  const input = $('cvSubirInput'), archivo = input.files[0], sid = seccionActual;
  input.value = '';  // así se puede volver a elegir el mismo archivo
  if (!archivo) return;
  if (!sid || !cv) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  if (cvSucio) {  // primero lo que se escribió (si no, la subida trabajaría sobre el CV anterior)
    await guardarCv();
    if (cvSucio) return;
  }
  if (cv.bGuardado && !confirm('Las filas que traiga este CV reemplazarán a las que ya tiene el currículum ' +
                               `${cv.nAnio} (las que no traiga quedan igual). ¿Subirlo?`)) return;
  const boton = $('cvSubir');
  boton.disabled = true;
  $('cvEstado').textContent = 'Leyendo el CV…';
  try {
    const r = await subirArchivo(`/api/secciones/${sid}/cv/subir`, archivo);
    if (sid !== seccionActual) return;
    cv = r.cv;
    marcarCv(false);
    verEditable('cv');
    mostrarCvExtraido(r.datosCv, r.resumen, r.avisos, new Date().toISOString(), r.cv.cNombreArchivoCv, true);
    mostrarMensaje(esc(r.mensaje), r.duplicado || r.bOtroDocente ? 'info' : 'ok');
    if ($('cvLado').value !== 'subido' || $('cvLadoPanel').hidden) verAlLado('cv', 'subido');  // al lado, para comparar
    else pintarLado('cv');
  } catch (e) {
    marcarCv(false);
    mostrarMensaje('No se pudo subir o leer el CV: ' + esc(e.message), 'error');
  } finally { boton.disabled = false; }
}

// Arrastrar el archivo sobre la pestaña Currículum también lo sube.
['dragover', 'drop'].forEach(t => $('panel-curriculum').addEventListener(t, (e) => {
  if (![...(e.dataTransfer?.types || [])].includes('Files')) return;
  e.preventDefault();
  if (t === 'drop' && e.dataTransfer.files.length) {
    const dt = new DataTransfer();
    dt.items.add(e.dataTransfer.files[0]);
    $('cvSubirInput').files = dt.files;
    subirCv();
  }
}));

// Lo que va a cada fila del CV ABET según el tipo de sección del CV (documentos/cv_subido.py _A_FILA).
const CV_DESTINO = {
  personal: 'Nombre y Enlaces (correo)', formacion: 'Grados Académicos y Título Profesional',
  experiencia: 'Experiencia Académica o Profesional (se reparte)', expAcademica: 'Experiencia Académica',
  colegiatura: 'Colegiatura Profesional', organizaciones: 'Miembro de Organizaciones Profesionales',
  premios: 'Premios y Reconocimientos', otrasAcademicas: 'Otras Actividades Académicas',
  publicaciones: 'Publicaciones más Relevantes', congresos: 'Participación como Asistente en Congresos…',
  otras: 'Otras Actividades', idiomas: 'Idiomas', enlaces: 'Enlaces',
};
const CV_RUBRO = {
  aGrados: 'Grados Académicos', aTitulos: 'Título Profesional', aColegiatura: 'Colegiatura Profesional',
  aExpAcademica: 'Experiencia Académica', aExpProfesional: 'Experiencia Profesional',
  aOrganizaciones: 'Miembro de Organizaciones Profesionales', aPremios: 'Premios y Reconocimientos',
  aOtrasAcademicas: 'Otras Actividades Académicas', aPublicaciones: 'Publicaciones más Relevantes',
  aCongresos: 'Participación como Asistente en Congresos, Conferencias, Cursos', aOtras: 'Otras Actividades',
  aIdiomas: 'Idiomas', aEnlaces: 'Enlaces',
};
const conSaltos = (t) => esc(t).replace(/\n/g, '<br>');

// Franja plegable con lo extraído del CV subido (abierta justo después de subirlo).
function mostrarCvExtraido(d, resumen, avisos, fecha, archivo, abierto = false) {
  const cont = $('cv-extraido');
  if (!d) { cont.innerHTML = ''; return; }
  const enlace = (e) => `${e.etiqueta ? e.etiqueta + ': ' : ''}${e.valor}`;
  let todo = '';
  if (d.formato === 'abet') {
    todo += uxBloque('Nombre', null, d.nombre ? `<p>${esc(d.nombre)}</p>` : '');
    Object.entries(d.filas || {}).forEach(([campo, items]) => {
      todo += uxBloque(CV_RUBRO[campo] || campo, items.length,
        uxLista(items.map(i => (typeof i === 'string' ? i : enlace(i)))));
    });
  } else {
    const personales = (d.datosPersonales || []).map(p => [p.campo || '—', p.valor]);
    todo += uxBloque('Datos personales', personales.length,
      (d.nombre ? `<p><b>Nombre (para el CV ABET):</b> ${esc(d.nombre)}</p>` : '') + uxTabla(['Campo', 'Valor'], personales));
    (d.secciones || []).filter(s => s.tipo !== 'personal').forEach(s => {
      const destino = s.tipo ? '→ ' + (CV_DESTINO[s.tipo] || s.tipo) : '→ no tiene fila en el CV ABET';
      const filas = (s.entradas || []).map(e => `<tr><td>${esc(e.periodo || '')}</td><td>${conSaltos(e.texto)}</td></tr>`).join('');
      todo += `<details><summary>${esc(s.titulo)}<span class="ux-n">(${(s.entradas || []).length})</span>` +
              `<span class="ux-destino">${esc(destino)}</span></summary><div class="ux-cuerpo">` +
              (filas ? `<table><thead><tr><th>Periodo</th><th>Texto</th></tr></thead><tbody>${filas}</tbody></table>` : '') +
              '</div></details>';
    });
    todo += uxBloque('Enlaces y correos encontrados', (d.enlaces || []).length, uxLista((d.enlaces || []).map(enlace)));
    if (d.fecha) todo += uxBloque('Lugar y fecha del CV', null, `<p>${esc(d.fecha)}</p>`);
  }
  const nAvisos = (avisos || []).length;
  cont.innerHTML = `<details${abierto ? ' open' : ''}><summary>Datos extraídos del CV` +
    `<span class="ux-fecha">${esc(archivo || '')}${fecha ? ' · ' + esc(new Date(fecha).toLocaleString()) : ''}</span>` +
    (nAvisos ? `<span class="ux-cuenta">${nAvisos} aviso${nAvisos > 1 ? 's' : ''}</span>` : '') + '</summary>' +
    (nAvisos ? `<div class="ux-aviso"><b>Revisa antes de firmar</b>${uxLista(avisos)}</div>` : '') +
    (resumen && resumen.length ? `<details class="ux-ok"><summary>Pasó al CV ABET <span class="ux-n">(${resumen.length})</span></summary>${uxLista(resumen)}</details>` : '') +
    `<details class="ux-todo"><summary>Ver todo lo extraído del CV</summary><div class="ux-todo-cuerpo">${todo}</div></details>` +
    '</details>';
}

// Al elegir un curso: lo ya extraído del CV de su docente (sin volver a subirlo).
async function cargarCvExtraido(sid) {
  try {
    const r = await fetch(`/api/secciones/${sid}/cv/extraido`);
    if (!r.ok || sid !== seccionActual) return;  // 404 = el docente todavía no subió su CV
    const x = await r.json();
    mostrarCvExtraido(x.cDatosCv, x.resumen, x.avisos, x.dExtraidoCv, x.cNombreArchivoCv);
  } catch (e) { /* sin conexión: no se muestra */ }
}

// =================================================================== 8b. resultados del estudiante (doc 03)
// Dos documentos editables, uno a la vez (botones "Excel · Medición" / "Word · Indicaciones"):
//   Excel 3: la plantilla oficial tal cual; se escriben solo las celdas que llena el docente (amarillo
//     al pasar el mouse). Al escribir se recalculan las fórmulas en el servidor y se actualizan los
//     resultados (sin volver a armar la hoja, salvo que cambie qué filas/columnas se ven).
//   Word 3.1: sus tablas (porcentajes por nivel, instrumentos y acciones de mejora) salen del Excel;
//     se pueden corregir a mano (lo corregido se marca y "↺" vuelve al valor del Excel).
// medicion = { celdas: {hoja: {"C8": "texto"}}, word: {id: texto}, bGuardado }
let medicion = null, resSucio = false, resHoja = 0, resCalculo = null, resPendiente = false, resForzar = false;
const PREF_RES_DOC = 'acre.resDoc';
let resDoc = recordado(PREF_RES_DOC) === 'word' ? 'word' : 'excel';

function marcarRes(sucio, texto) {
  resSucio = sucio;
  const estado = texto || (sucio ? 'Sin guardar' : !medicion ? '' : medicion.bGuardado ? 'Guardado' : 'Nuevo');
  $('resEstado').textContent = estado;
  $('resEstado').classList.toggle('sucio', sucio && !texto);
  $('resEstado').classList.toggle('calculando', !!texto);
}

function pintarDocRes() {
  $('resDocExcel').classList.toggle('activo', resDoc === 'excel');
  $('resDocWord').classList.toggle('activo', resDoc === 'word');
  $('resDocExcel').setAttribute('aria-pressed', String(resDoc === 'excel'));
  $('resDocWord').setAttribute('aria-pressed', String(resDoc === 'word'));
  $('resTextoDescarga').textContent = resDoc === 'excel' ? 'Descargar Excel' : 'Descargar Word';
  $('resVerEjemplo').textContent = resDoc === 'excel' ? 'Ejemplo oficial (Excel 3.2)' : 'Indicaciones originales (Word 3.1)';
  if (seccionActual) {
    $('resDescargarWord').href = VISORES.res.docx(seccionActual);
    $('resDescargarTodo').href = `/api/secciones/${seccionActual}/resultados/zip`;
  }
  pintarLado('res');  // la columna de al lado muestra el ejemplo de ESTE documento
}
pintarDocRes();

function cambiarDocRes(doc) {
  if (doc === resDoc) return;
  resDoc = doc;
  recordar(PREF_RES_DOC, doc);
  pintarDocRes();
  if (medicion) verEditable('res');
}

async function cargarRes() {
  const sid = seccionActual, ctx = secciones.find(s => s.nCodSec === sid);
  medicion = null;
  clearTimeout(resCalculo);
  marcarRes(false);
  if (!sid) return;
  $('contextoRes').textContent = ctx ? `${ctx.cNomCur} · ${ctx.cPeriodo}` : '';
  actualizarSelectorArchivos('res', 'editable');
  pintarDocRes();
  try {
    const r = await api(`/api/secciones/${sid}/resultados`);
    if (sid !== seccionActual) return;
    medicion = r;
  } catch (e) {
    if (sid === seccionActual) mostrarVisor('res', 'vacio', esc('No se pudo cargar la Medición de Resultados: ' + e.message));
    return;
  }
  marcarRes(false);
  resHoja = Math.max(0, (medicion.hojas || []).indexOf('Instrumentos de Evaluación'));  // donde se empieza a llenar
  verEditable('res');
}

// ---------- Excel 3: celdas que llena el docente
function montarExcelRes(doc) {
  const win = doc.defaultView;
  const estilo = doc.createElement('style');
  estilo.textContent = 'td.entrada { outline: none; } .hoja[data-x] td.entrada.marca-x { caret-color: transparent; }';
  doc.head.appendChild(estilo);
  win.addEventListener('hoja', (e) => { resHoja = e.detail; emparejarHoja($('resDocFrame'), $('resLadoFrame')); });
  resHoja = win.hojaActiva || 0;
  emparejarHoja($('resDocFrame'), $('resLadoFrame'));
  doc.querySelectorAll('.hoja').forEach(div => {
    const hoja = div.dataset.hoja;
    const filas = div.dataset.filas.split(',').map(Number), cols = div.dataset.cols.split(',').map(Number);
    const zonaX = div.dataset.x ? limitesRango(div.dataset.x) : null;
    const celdas = new Map();
    div.querySelectorAll('td[data-k]').forEach(td => celdas.set(td.dataset.k, td));
    div._mapa = { filas, cols, celdas };
    div.querySelectorAll('td.entrada').forEach(td => {
      const [f, c] = td.dataset.k.split(',').map(Number);
      const esX = zonaX && f >= zonaX[0] && f <= zonaX[2] && c >= zonaX[1] && c <= zonaX[3];
      td.tabIndex = 0;
      if (esX) {
        td.classList.add('marca-x');
        td.title = 'Clic: poner o quitar la X (la capacidad que mide este instrumento)';
        td.addEventListener('click', () => ponerCelda(td, hoja, td.textContent.trim() ? '' : 'X'));
      } else {
        try { td.contentEditable = 'plaintext-only'; } catch (e) { td.contentEditable = 'true'; }
        if (td.contentEditable !== 'plaintext-only') td.contentEditable = 'true';
        td.spellcheck = false;
        td.addEventListener('input', () => {
          if (!td.textContent && td.innerHTML) td.innerHTML = '';
          anotarCelda(td, hoja, td.innerText.replace(/\n+$/, ''));
        });
        td.addEventListener('paste', (e) => pegarEnHoja(e, td, div));
      }
      td.addEventListener('keydown', (e) => teclaEnHoja(e, td, div, esX));
      td.addEventListener('focusout', () => { if (resPendiente) setTimeout(recargarSiHaceFalta, 50); });
    });
  });
  montarAccionesIA(doc);
}

// ---------- Acciones de Mejora con IA (hoja "Acciones de Mejora", E5:E16)
// La IA analiza los resultados de cada capacidad (porcentaje por nivel, nivel de logro, instrumentos), dice
// por qué pudo pasar y escribe sus acciones (app/ia.py generar_acciones_mejora). "Generar todas con IA" en
// el título de la columna; "↻" al lado de cada acción cambia solo esa. No se guarda hasta pulsar Guardar.
// medicion.analisisIA = {k: {codigo, nivel, texto}}: el análisis de cada grupo (solo en pantalla).
const HOJA_ACCIONES = 'Acciones de Mejora';
let resIA = false;

function montarAccionesIA(doc) {
  const div = [...doc.querySelectorAll('.hoja')].find(d => d.dataset.hoja === HOJA_ACCIONES);
  if (!div || !div._mapa) return;
  const estilo = doc.createElement('style');
  estilo.textContent = `
    button.ia { font: 600 11px system-ui, sans-serif; cursor: pointer; border-radius: 4px; }
    button.ia:disabled { opacity: .45; cursor: progress; }
    button.ia-todas { display: block; margin: 3px auto 1px; padding: 2px 9px; background: #7a1f2b; color: #fff; border: 0; }
    button.ia-todas:hover { background: #5e1721; color: #fff; }
    button.ia-fila { position: absolute; z-index: 5; width: 20px; height: 20px; padding: 0; line-height: 18px;
                     background: #fff; color: #7a1f2b; border: 1px solid rgba(122,31,43,.55); opacity: .8; }
    button.ia-fila:hover { opacity: 1; background: #fbeff1; color: #7a1f2b; }
    .ia-analisis { margin: 10px 12px 0; padding: 8px 30px 8px 10px; position: relative; font: 12.5px/1.45 system-ui, sans-serif;
                   background: #fffbea; border: 1px solid #ecd9a0; border-radius: 6px; color: #3d3420; }
    .ia-analisis p { margin: 4px 0 0; }
    .ia-analisis button { position: absolute; top: 4px; right: 6px; border: 0; background: none; font-size: 16px; cursor: pointer; color: #6b5d3a; }`;
  doc.head.appendChild(estilo);
  div.style.position = 'relative';  // los botones "↻" se ubican dentro de la hoja y se desplazan con ella
  const titulo = [...div.querySelectorAll('td')].find(td => td.textContent.trim() === 'Acción de Mejora');
  if (titulo) {
    titulo.appendChild(botonUi(doc, 'Generar todas con IA',
      'La IA analiza los resultados de cada capacidad y escribe sus acciones de mejora', () => accionesIA(null), 'ia ia-todas'));
  }
  const filas = [];
  for (let f = 5; f <= 16; f++) {
    const td = div._mapa.celdas.get(`${f},5`);
    if (!td || !td.classList.contains('entrada')) continue;
    // solo las capacidades en rojo o amarillo (85% o menos) llevan acciones de mejora
    const nivelTd = div._mapa.celdas.get(`${5 + 3 * Math.floor((f - 5) / 3)},4`);
    const nivel = nivelTd ? parseFloat(nivelTd.textContent.replace(',', '.')) : NaN;
    if (!(nivel <= 85)) continue;
    td.style.paddingRight = '26px';  // el texto no pasa por debajo del botón
    const k = Math.floor((f - 5) / 3), analisis = medicion.analisisIA && medicion.analisisIA[k];
    const b = botonUi(doc, '↻', 'Cambiar solo esta acción de mejora (IA)' + (analisis ? `\n\nAnálisis: ${analisis.texto}` : ''),
                      () => accionesIA(f), 'ia ia-fila');
    div.appendChild(b);
    filas.push([td, b]);
  }
  const ubicar = () => {
    if (!div.classList.contains('activa')) return;
    const r0 = div.getBoundingClientRect();
    filas.forEach(([td, b]) => {
      const r = td.getBoundingClientRect();
      b.style.top = (r.top - r0.top + div.scrollTop + 3) + 'px';
      b.style.left = (r.right - r0.left + div.scrollLeft - 23) + 'px';
    });
  };
  ubicar();
  doc.defaultView.addEventListener('resize', ubicar);
  doc.defaultView.addEventListener('hoja', () => setTimeout(ubicar));
  div.addEventListener('input', ubicar);  // al escribir, la fila puede crecer
  pintarAnalisisIA(div);
}

// El análisis de la IA (por qué pasó, por capacidad) arriba de la tabla, hasta que se cierre.
function pintarAnalisisIA(div) {
  const doc = div.ownerDocument;
  div.querySelectorAll('.ia-analisis').forEach(x => x.remove());
  const datos = Object.entries(medicion.analisisIA || {});
  if (!datos.length) return;
  const caja = doc.createElement('div');
  caja.className = 'ia-analisis';
  caja.innerHTML = '<b>Análisis de la IA</b>' + datos.map(([k, a]) =>
    `<p><b>${esc(a.codigo)}${typeof a.nivel === 'number' ? ` · ${Math.round(a.nivel * 100)}%` : ''}:</b> ${esc(a.texto)}</p>`).join('');
  caja.appendChild(botonUi(doc, '×', 'Cerrar el análisis', () => { medicion.analisisIA = {}; caja.remove(); setTimeout(() => doc.defaultView.dispatchEvent(new Event('resize'))); }));
  div.insertBefore(caja, div.firstChild);
}

async function accionesIA(fila) {
  const sid = seccionActual, doc = $('resDocFrame').contentDocument;
  if (!sid || !medicion || resIA) return;
  const div = doc && [...doc.querySelectorAll('.hoja')].find(d => d.dataset.hoja === HOJA_ACCIONES);
  const escritas = div ? [...div.querySelectorAll('td.entrada')].filter(td => /^\d+,5$/.test(td.dataset.k) && td.textContent.trim()).length : 0;
  if (fila === null && escritas && !confirm(`Se reemplazan las acciones de mejora que ya están escritas (${escritas}) por las que ` +
      'proponga la IA. No se guarda hasta que pulses Guardar. ¿Continuar?')) return;
  resIA = true;
  if (div) div.querySelectorAll('button.ia').forEach(b => { b.disabled = true; });
  marcarRes(resSucio, 'La IA está analizando…');
  try {
    const r = await enviarJson('POST', `/api/secciones/${sid}/resultados/acciones-ia`, { celdas: medicion.celdas, fila });
    if (sid !== seccionActual || !medicion) return;
    Object.assign(medicion.celdas[HOJA_ACCIONES] = medicion.celdas[HOJA_ACCIONES] || {}, r.cambios);
    medicion.analisisIA = medicion.analisisIA || {};
    Object.entries(r.analisis || {}).forEach(([k, texto]) => { medicion.analisisIA[k] = { ...(r.capacidades[k] || {}), texto }; });
    marcarRes(true);
    const n = Object.entries(r.cambios).filter(([k, t]) => t && k.startsWith('E')).length;
    mostrarMensaje(fila !== null ? 'La IA cambió esa acción de mejora. Revísala y pulsa Guardar.'
      : n ? `La IA escribió ${n} acciones de mejora, solo para las capacidades en rojo o amarillo (arriba de la tabla ` +
            'está su análisis). Revísalas y pulsa Guardar.'
      : 'Todas las capacidades están en verde (más de 85%): no hacen falta acciones de mejora.', 'ok');
    recargarRes(null);  // la hoja se vuelve a armar con lo nuevo (en la misma posición)
  } catch (e) {
    marcarRes(resSucio);
    mostrarMensaje('No se pudo generar con IA: ' + esc(e.message), 'error');
    if (div) div.querySelectorAll('button.ia').forEach(b => { b.disabled = false; });
  } finally { resIA = false; }
}

// La hoja del ejemplo de al lado sigue a la que se edita, y al revés (se emparejan por el nombre de la hoja).
function emparejarHoja(desde, hacia) {
  const doc = desde.contentDocument, win = hacia.contentWindow;
  const activa = doc && doc.querySelector('.pestanas button.activa');
  if (!activa || !win || typeof win.ver !== 'function') return;  // sin pestañas (Word, cargando…): nada que emparejar
  const k = [...win.document.querySelectorAll('.pestanas button')].findIndex(b => b.textContent === activa.textContent);
  if (k >= 0 && win.hojaActiva !== k) win.ver(k);
}
$('resLadoFrame').addEventListener('load', () => {
  $('resLadoFrame').contentWindow.addEventListener('hoja', () => emparejarHoja($('resLadoFrame'), $('resDocFrame')));
  emparejarHoja($('resDocFrame'), $('resLadoFrame'));  // el ejemplo abre en la hoja que se está editando
});

function limitesRango(rango) {
  const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(rango);
  const col = (l) => [...l].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  return [Number(m[2]), col(m[1]), Number(m[4]), col(m[3])];
}
const letraColumna = (c) => { let s = ''; for (; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + (c - 1) % 26) + s; return s; };
const claveCelda = (td) => { const [f, c] = td.dataset.k.split(',').map(Number); return letraColumna(c) + f; };

function anotarCelda(td, hoja, texto) {
  (medicion.celdas[hoja] = medicion.celdas[hoja] || {})[claveCelda(td)] = texto;
  marcarRes(true);
  programarCalculo();
}
function ponerCelda(td, hoja, texto) {
  td.textContent = texto;
  anotarCelda(td, hoja, texto);
}

// Enter / Tab / flechas: a la celda editable vecina (como en Excel).
function teclaEnHoja(e, td, div, esX) {
  const mov = { Enter: [e.shiftKey ? -1 : 1, 0], Tab: [0, e.shiftKey ? -1 : 1], ArrowDown: [1, 0], ArrowUp: [-1, 0] };
  let paso = mov[e.key];
  if (!paso && (e.key === 'ArrowLeft' || e.key === 'ArrowRight')) {
    const sel = td.ownerDocument.getSelection(), largo = td.textContent.length;
    const pos = esX || !sel.rangeCount ? 0 : sel.getRangeAt(0).startOffset;
    if (esX || (e.key === 'ArrowLeft' && pos === 0) || (e.key === 'ArrowRight' && pos >= largo)) paso = [0, e.key === 'ArrowLeft' ? -1 : 1];
  }
  if (esX && [' ', 'x', 'X'].includes(e.key)) { e.preventDefault(); ponerCelda(td, div.dataset.hoja, td.textContent.trim() ? '' : 'X'); return; }
  if (esX && (e.key === 'Delete' || e.key === 'Backspace')) { e.preventDefault(); ponerCelda(td, div.dataset.hoja, ''); return; }
  if (!paso || e.ctrlKey || e.metaKey || e.altKey) return;
  e.preventDefault();
  const destino = celdaVecina(div, td, paso[0], paso[1]);
  if (!destino && paso[0] > 0 && resPendiente) {  // al final de lo que se ve: se arma con más filas
    const [f, c] = td.dataset.k.split(',').map(Number);
    recargarRes({ hoja: div.dataset.hoja, k: `${f + 1},${c}` });
    return;
  }
  if (destino) {
    destino.focus();
    const sel = destino.ownerDocument.getSelection(), r = destino.ownerDocument.createRange();
    r.selectNodeContents(destino);
    sel.removeAllRanges(); sel.addRange(r);
  }
}
function celdaVecina(div, td, df, dc) {
  const { filas, cols, celdas } = div._mapa;
  const [f, c] = td.dataset.k.split(',').map(Number);
  let i = filas.indexOf(f), j = cols.indexOf(c);
  for (let n = 0; n < 400; n++) {
    i += df; j += dc;
    if (i < 0 || j < 0 || i >= filas.length || j >= cols.length) return null;
    const v = celdas.get(`${filas[i]},${cols[j]}`);
    if (v && v.classList.contains('entrada')) return v;
  }
  return null;
}

// Pegar un bloque copiado de Excel (filas con saltos, columnas con tabulaciones) desde esta celda.
function pegarEnHoja(e, td, div) {
  const texto = (e.clipboardData || window.clipboardData).getData('text/plain');
  e.preventDefault();
  const filasTxt = texto.replace(/\r/g, '').replace(/\n+$/, '').split('\n').map(l => l.split('\t'));
  if (filasTxt.length === 1 && filasTxt[0].length === 1) { td.ownerDocument.execCommand('insertText', false, filasTxt[0][0]); return; }
  const { filas, cols, celdas } = div._mapa;
  const [f, c] = td.dataset.k.split(',').map(Number);
  const i0 = filas.indexOf(f), j0 = cols.indexOf(c);
  const hoja = div.dataset.hoja, propias = (medicion.celdas[hoja] = medicion.celdas[hoja] || {});
  let puestas = 0, fuera = false;
  filasTxt.forEach((fila, a) => fila.forEach((valor, b) => {
    // más abajo de lo que se ve: las filas siguen seguidas (el servidor descarta lo que no se puede llenar)
    const ff = i0 + a < filas.length ? filas[i0 + a] : filas[filas.length - 1] + (i0 + a - filas.length + 1);
    const cc = cols[j0 + b];
    if (cc === undefined) return;
    const destino = celdas.get(`${ff},${cc}`);
    if (destino && (!destino.classList.contains('entrada') || destino.classList.contains('marca-x'))) return;
    if (destino) destino.textContent = valor.trim(); else fuera = true;
    propias[letraColumna(cc) + ff] = valor.trim();
    puestas++;
  }));
  if (puestas) { marcarRes(true); resForzar = fuera; programarCalculo(0); }
}

// Recalcular en el servidor (0,6 s después de dejar de escribir) y poner los resultados en la hoja.
function programarCalculo(espera = 600) {
  clearTimeout(resCalculo);
  resCalculo = setTimeout(recalcularRes, espera);
}
async function recalcularRes() {
  const sid = seccionActual, frame = $('resDocFrame');
  if (!sid || !medicion || resDoc !== 'excel') return;
  marcarRes(resSucio, 'Calculando…');
  try {
    const r = await enviarJson('POST', `/api/secciones/${sid}/resultados/calcular`, { celdas: medicion.celdas });
    if (sid !== seccionActual || resDoc !== 'excel') return;
    const doc = frame.contentDocument, meta = frame.contentWindow && frame.contentWindow.resultados;
    if (!doc || !meta) return;
    aplicarParche(doc, r.celdas);
    marcarRes(resSucio);
    if (r.estructura !== meta.estructura) {  // cambian filas/columnas visibles (más estudiantes, otras capacidades)
      resPendiente = true;
      const activa = doc.activeElement && doc.activeElement.classList && doc.activeElement.classList.contains('entrada')
        ? doc.activeElement : null;
      if (resForzar || !activa) recargarRes(activa ? { hoja: activa.closest('.hoja').dataset.hoja, k: activa.dataset.k } : null);
    }
    resForzar = false;
  } catch (e) { marcarRes(resSucio); mostrarMensaje('No se pudo recalcular: ' + e.message, 'error'); }
}
function aplicarParche(doc, celdas) {
  Object.entries(celdas).forEach(([hoja, cambios]) => {
    const div = [...doc.querySelectorAll('.hoja')].find(d => d.dataset.hoja === hoja);
    if (!div || !div._mapa) return;
    Object.entries(cambios).forEach(([k, [texto, color, fondo, negrita, icono]]) => {
      const td = div._mapa.celdas.get(k);
      if (!td) return;
      const valor = td.querySelector(':scope > .v');  // celda con semáforo: el ícono y el valor van aparte
      if (valor) {
        if (valor.textContent !== texto) valor.textContent = texto;
        td.querySelector(':scope > .icono').style.color = icono || 'transparent';
      } else if (!td.classList.contains('entrada') && td.firstElementChild === null && td.textContent !== texto) td.textContent = texto;
      if (td.dataset.base === undefined) td.dataset.base = JSON.stringify([td.style.color, td.style.background, td.style.fontWeight]);
      const base = JSON.parse(td.dataset.base);
      td.style.color = color || base[0];
      td.style.background = fondo || base[1];
      td.style.fontWeight = negrita || base[2];
    });
  });
}
function recargarSiHaceFalta() {
  const doc = $('resDocFrame').contentDocument;
  if (!resPendiente || resDoc !== 'excel') return;
  if (doc && doc.activeElement && doc.activeElement.classList && doc.activeElement.classList.contains('entrada')) return;
  recargarRes(null);
}
// Vuelve a armar la hoja (con lo que hay en memoria) en la misma pestaña y posición; enfocar = {hoja, k}.
function recargarRes(enfocar) {
  const frame = $('resDocFrame');
  resPendiente = false;
  const activa = frame.contentDocument && frame.contentDocument.querySelector('.hoja.activa');  // cada hoja se desplaza sola
  const scroll = activa ? [activa.scrollLeft, activa.scrollTop] : [0, 0];
  mostrarEditable('res', true, (d) => {
    const nueva = d.querySelector('.hoja.activa');
    if (nueva) { nueva.scrollLeft = scroll[0]; nueva.scrollTop = scroll[1]; }
    if (!enfocar) return;
    const div = [...d.querySelectorAll('.hoja')].find(x => x.dataset.hoja === enfocar.hoja);
    const td = div && div._mapa && div._mapa.celdas.get(enfocar.k);
    if (td) td.focus();
  });
}

// ---------- Word 3.1: tablas llenas desde el Excel, corregibles
function montarWordRes(doc) {
  const automaticos = doc.defaultView.word31 || {};
  const estilo = doc.createElement('style');
  estilo.textContent = `.corregido { box-shadow: inset 0 -2px 0 rgba(122,31,43,.55); }
    button.ui.volver { margin-left: 4px; padding: 0 5px; font-size: 10px; vertical-align: 1px; }`;
  doc.head.appendChild(estilo);
  reemplazarMarcas(doc, (clave) => {
    const m = /^w:(.+)$/.exec(clave);
    if (!m) return null;
    const id = m[1], auto = automaticos[id] ?? '';
    const valor = medicion.word[id] ?? auto;
    const multilinea = /^acc/.test(id) || valor.includes('\n');
    const contenedor = doc.createElement(multilinea ? 'div' : 'span');
    const pintar = () => {
      contenedor.replaceChildren();
      const actual = medicion.word[id] ?? auto;
      const campo = editable(doc, { valor: actual, ph: '', multilinea,
        alCambiar: (v) => {
          if (v === auto) delete medicion.word[id]; else medicion.word[id] = v;
          campo.classList.toggle('corregido', id in medicion.word);
          volver.hidden = !(id in medicion.word);
          marcarRes(true);
        } });
      campo.classList.toggle('corregido', id in medicion.word);
      campo.title = `Del Excel: ${auto || '(vacío)'}`;
      const volver = botonUi(doc, '↺', 'Volver al valor del Excel', () => { delete medicion.word[id]; marcarRes(true); pintar(); }, 'volver');
      volver.hidden = !(id in medicion.word);
      contenedor.append(campo, volver);
    };
    pintar();
    return multilinea ? { el: contenedor, bloque: true } : { el: contenedor };
  });
}

async function guardarRes() {
  if (!seccionActual || !medicion) { mostrarMensaje('Elige un curso primero.', 'error'); return; }
  const boton = $('resGuardar'), sid = seccionActual;
  boton.disabled = true;
  try {
    await enviarJson('PUT', `/api/secciones/${sid}/resultados`, { celdas: medicion.celdas, word: medicion.word });
    if (sid === seccionActual) { medicion.bGuardado = true; marcarRes(false); }
    mostrarMensaje('Medición de Resultados guardada.', 'ok');
  } catch (e) { mostrarMensaje('No se pudo guardar: ' + e.message, 'error'); }
  finally { boton.disabled = false; }
}

// "Descargar" con cambios sin guardar: primero se guardan.
$('resDescargarWord').addEventListener('click', async (e) => {
  if (!resSucio) return;
  e.preventDefault();
  await guardarRes();
  if (!resSucio) location.href = $('resDescargarWord').href;
});
// "Descargar todo": el Excel y el Word 3.1 en un .zip (igual: si hay cambios, primero se guardan).
$('resDescargarTodo').addEventListener('click', async (e) => {
  if (!seccionActual || !medicion) { e.preventDefault(); mostrarMensaje('Elige un curso primero.', 'error'); return; }
  $('resDescargarTodo').href = `/api/secciones/${seccionActual}/resultados/zip`;
  if (!resSucio) return;
  e.preventDefault();
  await guardarRes();
  if (!resSucio) location.href = $('resDescargarTodo').href;
});

// =================================================================== 9. referencias (Prueba, Fin de curso, guías)
// Estas pestañas todavía no generan documentos: muestran sus formatos y ejemplos oficiales
// (base/archivos, intactos) en un visor: PDF tal cual, Word y Excel como página.
const REFERENCIAS = {
  'prueba-entrada': 'Prueba de Entrada (05 Entrance Examination)',
  'fin-curso': 'Informe de Fin de Curso (06 Semester-End Faculty Report)',
  'guias': 'Instructivo Docente y Manual de nomenclatura',
};

function montarReferencias() {
  Object.entries(REFERENCIAS).forEach(([pestana, titulo]) => {
    const panel = $('panel-' + pestana);
    const archivos = formatosOficiales.filter(f => f.cPestana === pestana);
    if (!panel || panel.dataset.montado) return;
    panel.dataset.montado = '1';
    panel.innerHTML = `
      <div class="ref-barra">
        <select class="ref-sel" aria-label="Documento">${archivos.map(f =>
          `<option value="${f.cCodPla}">${esc(f.cNombreArchivo)}${f.bExiste ? '' : ' (falta)'}</option>`).join('')}</select>
        <a class="ref-desc" href="#"><button type="button" class="secundario">${ICONO.descargar} Descargar</button></a>
        <span class="ref-nota" title="${esc(titulo)}: formatos oficiales">Solo lectura</span>
      </div>
      <iframe class="ref-frame" title="${esc(titulo)}"></iframe>
      <div class="ref-vacio" style="display:none"></div>`;
    const sel = panel.querySelector('.ref-sel');
    sel.addEventListener('change', () => verReferencia(panel));
    panel.dataset.pendiente = '1';  // se carga al abrir la pestaña (los Excel pesan)
    if (panel.classList.contains('activo')) { delete panel.dataset.pendiente; verReferencia(panel); }  // pestaña recordada
  });
}

async function verReferencia(panel) {
  const codigo = panel.querySelector('.ref-sel').value, frame = panel.querySelector('.ref-frame');
  const vacio = panel.querySelector('.ref-vacio');
  panel.querySelector('.ref-desc').href = `/api/plantillas/${codigo}?descargar=1`;
  vacio.style.display = ''; vacio.textContent = 'Cargando…'; frame.style.display = 'none';
  try {
    const res = await fetch(`/api/plantillas/${codigo}/vista`);
    if (!res.ok) { const c = await res.json().catch(() => null); vacio.textContent = (c && c.detail) || 'No se pudo mostrar.'; return; }
    if (panel.urlObjeto) URL.revokeObjectURL(panel.urlObjeto);
    panel.urlObjeto = URL.createObjectURL(await res.blob());
    frame.src = panel.urlObjeto; frame.style.display = ''; vacio.style.display = 'none';
  } catch (e) { vacio.textContent = 'No se pudo conectar con el servidor.'; }
}

document.querySelectorAll('.tabs button').forEach(btn => btn.addEventListener('click', () => {
  const panel = $('panel-' + btn.dataset.tab);
  if (panel && panel.dataset.pendiente) { delete panel.dataset.pendiente; verReferencia(panel); }
}));

// =================================================================== 10. tema claro / oscuro (solo presentación)
// Por defecto sigue el tema del sistema; el botón de la barra lo cambia y se recuerda en este
// navegador (si coincide con el del sistema se olvida y vuelve a seguirlo). La hoja del Word sigue
// blanca como papel: en oscuro solo se oscurece la "mesa" alrededor de la hoja dentro del visor.
const PREF_TEMA = 'acre.tema';
const temaSistema = window.matchMedia('(prefers-color-scheme: dark)');
const CSS_TEMA_HOJA = `
  html[data-tema="oscuro"]:has(.hoja) { background: #2a2c30 !important; }
  html[data-tema="oscuro"] .hoja { box-shadow: 0 2px 14px rgba(0,0,0,.55) !important; }`;

// Pasa el tema a un visor (Word como HTML, mismo origen). PDF u otros: se ven como siempre.
function temaEnFrame(frame) {
  try {
    const d = frame.contentDocument;
    if (!d || !d.documentElement) return;
    d.documentElement.dataset.tema = document.documentElement.dataset.tema;
    if (d.head && !d.getElementById('acre-tema')) {
      const estilo = d.createElement('style');
      estilo.id = 'acre-tema';
      estilo.textContent = CSS_TEMA_HOJA;
      d.head.appendChild(estilo);
    }
  } catch (e) { /* otro origen: sin tema */ }
}

function aplicarTema(tema) {
  document.documentElement.dataset.tema = tema;
  const texto = `Cambiar a modo ${tema === 'oscuro' ? 'claro' : 'oscuro'}`;
  $('btnTema').title = texto;
  $('btnTema').setAttribute('aria-label', texto);
  document.querySelectorAll('iframe').forEach(temaEnFrame);
}

$('btnTema').addEventListener('click', () => {
  const tema = document.documentElement.dataset.tema === 'oscuro' ? 'claro' : 'oscuro';
  try {
    if (tema === (temaSistema.matches ? 'oscuro' : 'claro')) localStorage.removeItem(PREF_TEMA);
    else localStorage.setItem(PREF_TEMA, tema);
  } catch (e) { /* sin almacenamiento: dura hasta recargar */ }
  aplicarTema(tema);
});
temaSistema.addEventListener('change', (e) => {
  let elegido = null;
  try { elegido = localStorage.getItem(PREF_TEMA); } catch (err) { /* sin almacenamiento */ }
  if (!elegido) aplicarTema(e.matches ? 'oscuro' : 'claro');
});
// Cada visor que termina de cargar recibe el tema actual (los eventos load se capturan aquí).
document.addEventListener('load', (e) => { if (e.target.tagName === 'IFRAME') temaEnFrame(e.target); }, true);
aplicarTema(document.documentElement.dataset.tema || 'claro');

// =================================================================== 11. zona de subida del sílabo UCSM (solo presentación)
// Muestra el archivo elegido (o soltado) y resalta al arrastrar.
const zonaSubida = document.querySelector('.zona-subida');
function pintarArchivoElegido() {
  const archivo = $('silUcsmInput').files[0];
  $('silUcsmNombre').textContent = archivo ? archivo.name : '';
  zonaSubida.classList.toggle('con-archivo', !!archivo);
}
$('silUcsmInput').addEventListener('change', pintarArchivoElegido);
['dragenter', 'dragover'].forEach(t => zonaSubida.addEventListener(t, () => zonaSubida.classList.add('soltando')));
['dragleave', 'drop'].forEach(t => zonaSubida.addEventListener(t, () => zonaSubida.classList.remove('soltando')));
// Tras subir, el archivo se limpia: se nota porque cambian los avisos de la subida.
new MutationObserver(pintarArchivoElegido).observe($('silUcsmAvisos'), { childList: true, subtree: true });

// =================================================================== 12. menú "Opciones" (solo presentación)
// La flecha de "Opciones" elige qué se ve al lado del Word (sílabo UCSM o ejemplo oficial) con la doble
// columna de siempre: la misma opción otra vez, o "Quitar la columna", la cierra.
function verAlLado(v, cual) {
  const abierta = !$(v + 'LadoPanel').hidden;
  if (!cual || (abierta && $(v + 'Lado').value === cual)) {
    if (abierta) alternarDoble(v, false);
  } else {
    $(v + 'Lado').value = cual;
    pintarLado(v, true);                 // recuerda la elección (y la carga si la columna ya está abierta)
    if (!abierta) alternarDoble(v, true);
  }
  $(v + 'Menu').open = false;
}
// El botón "Opciones" (sin la flecha) abre o cierra la segunda columna con lo último elegido.
function alternarColumna(v) {
  cerrarMenus();
  alternarDoble(v);
}
// Marca para lectores de pantalla cuál opción está puesta (lo visual lo hace estilos.css).
['sil', 'mej', 'cv', 'res'].forEach(v => $(v + 'Menu').addEventListener('toggle', () => {
  const abierta = !$(v + 'LadoPanel').hidden, cual = $(v + 'Lado').value;
  $(v + 'Menu').querySelectorAll('.menu-item[data-lado]').forEach(b =>
    b.setAttribute('aria-checked', String(abierta && b.dataset.lado === cual)));
}));
// El menú se cierra al hacer clic fuera, al pasar al documento (iframe) o con Escape.
const cerrarMenus = (excepto) => document.querySelectorAll('details.menu[open]').forEach(d => {
  if (!excepto || !d.contains(excepto)) d.open = false;
});
document.addEventListener('click', (e) => cerrarMenus(e.target));
window.addEventListener('blur', () => cerrarMenus());
document.addEventListener('keydown', (e) => {
  const abierto = e.key === 'Escape' && document.querySelector('details.menu[open]');
  if (abierto) { abierto.open = false; abierto.querySelector('summary').focus(); }
});

// =================================================================== 14. AcreBot: chat
// Botón "Bot" abajo a la derecha. Se elige con botones o se escribe con palabras (lo interpreta la IA del
// proyecto: /api/bot/interpretar). Lo que solo arma las opciones (cursos, campos, valor actual) se lee
// directo de /api/bot; el TRABAJO (resumen, ver un curso, guardar un cambio) lo hace el robot de UiPath de
// esta PC: el proceso «AcreBotChat» corre en UiPath Assistant y toma los pedidos (/api/bot/uipath). Si el
// robot está apagado o no responde, se ofrece hacerlo directo.
const bot = { espera: null };
const DOC_BOT = { silabo: 'Sílabo ABET', cv: 'CV del docente', formato3: 'Formato 3 (Medición de resultados)' };
const formulario = (datos) => ({ method: 'POST', body: new URLSearchParams(datos) });

async function botApi(datos) {  // directo al sistema: texto
  const res = await fetch('/api/bot', formulario(datos));
  return (await res.text()).replace(/\r\n/g, '\n');
}
async function botLista(datos) {
  const t = await botApi(datos);
  if (t.startsWith('ERROR')) throw new Error(t.replace(/^ERROR:\s*/, ''));
  return t.split(';');
}
function botDecir(texto, quien = 'bot', clase = '') {  // quien: 'bot' o 'yo'
  const div = document.createElement('div');
  div.className = `bot-msg de-${quien} ${clase}`.trim();
  div.textContent = texto;
  $('botMensajes').appendChild(div);
  $('botMensajes').scrollTop = $('botMensajes').scrollHeight;
  return div;
}
function botError(texto) { botDecir(texto.replace(/^ERROR:\s*/, ''), 'bot', 'error'); }
// Botones de respuesta: [[texto, función], ...]; al elegir uno se ve como mensaje del usuario.
function botOpciones(opciones) {
  const caja = $('botOpciones');
  caja.innerHTML = '';
  opciones.forEach(([texto, accion]) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.textContent = texto;
    b.addEventListener('click', () => { caja.innerHTML = ''; bot.espera = null; botDecir(texto, 'yo'); accion(); });
    caja.appendChild(b);
  });
  $('botMensajes').scrollTop = $('botMensajes').scrollHeight;  // los botones achican el chat: que se vea lo último
}
function botPedirTexto(pregunta, alResponder) {
  botDecir(pregunta);
  bot.espera = alResponder;
  $('botTexto').focus();
}
function botMenu(otraVez = false) {
  if (!otraVez) botDecir('¿Qué quieres hacer? Elige una opción o escríbelo con tus palabras, por ejemplo: «cambia la resolución de Gestión del Conocimiento a 1234-CU-2026».');
  botOpciones([
    ['Resumen de todo el proyecto', () => botUiPath({ accion: 'resumen' })],
    ['Ver todo de un curso', () => botCurso((sid) => botUiPath({ accion: 'curso', curso: sid }))],
    ['Modificar Sílabo ABET', () => botCurso((sid) => botCampo(sid, 'silabo'))],
    ['Modificar CV', () => botCurso((sid) => botCampo(sid, 'cv'))],
    ['Modificar Formato 3', () => botCurso((sid) => botCampo(sid, 'formato3'))],
  ]);
}
async function botCurso(seguir) {
  const actual = secciones.find(s => s.nCodSec === seccionActual);
  const lista = async () => {
    try {
      const cursos = await botLista({ accion: 'cursos' });
      botDecir('¿Qué curso?');
      botOpciones(cursos.map(c => [c.replace(/\s*\[[^\]]+\]\s*$/, ''), () => seguir(c.match(/\[([^\]]+)\]\s*$/)[1])]));
    } catch (e) { botError(e.message); botMenu(true); }
  };
  if (!actual) return lista();
  botDecir('¿De qué curso?');
  botOpciones([[`Este: ${actual.cNomCur}`, () => seguir(actual.nCodSec)], ['Otro curso', lista]]);
}
async function botCampo(sid, doc) {
  try {
    const campos = await botLista({ accion: 'campos', curso: sid, doc });
    botDecir(doc === 'formato3' ? '¿Qué hoja del Formato 3?' : `¿Qué quieres cambiar de ${DOC_BOT[doc]}?`);
    botOpciones([...campos.map(c => [c, () => doc === 'formato3' ? botCelda(sid, c) : botValor(sid, doc, c)]),
                 ['Volver al menú', () => botMenu(true)]]);
  } catch (e) { botError(e.message); botMenu(true); }
}
function botCelda(sid, hoja) {
  botPedirTexto('¿Qué celda? Escribe por ejemplo E7, o un rango de una sola columna o fila como C7:C30.',
                (t) => botValor(sid, 'formato3', `${hoja.replace(/\s*\(celdas.*\)\s*$/, '')}!${t.trim()}`));
}
async function botValor(sid, doc, campo) {
  const actual = await botApi({ accion: 'valor', curso: sid, doc, campo });
  if (actual.startsWith('ERROR')) { botError(actual); return botMenu(true); }
  botDecir('Valor actual:\n' + actual);
  botPedirTexto('Escribe el valor nuevo. «|» separa elementos o líneas, «+» al inicio agrega a una lista y «-» lo deja vacío.',
                (nuevo) => botConfirmar({ accion: 'cambiar', curso: sid, doc, campo, valor: nuevo }));
  $('botOpciones').innerHTML = '';
  const cancelar = document.createElement('button');
  cancelar.type = 'button';
  cancelar.textContent = 'Cancelar';
  cancelar.addEventListener('click', () => { bot.espera = null; $('botOpciones').innerHTML = ''; botDecir('Cancelar', 'yo'); botMenu(true); });
  $('botOpciones').appendChild(cancelar);
}
function botConfirmar(datos) {
  const curso = secciones.find(s => s.nCodSec === datos.curso);
  botDecir(`Voy a guardar en ${DOC_BOT[datos.doc] || datos.doc}${curso ? ' de ' + curso.cNomCur : ''}:\n` +
           `«${datos.campo}» = ${datos.valor}\n¿Lo hago?`);
  botOpciones([['Sí, guardar', () => botUiPath(datos, (t) => botRefrescar(datos.curso, t))], ['Cancelar', () => botMenu(true)]]);
}
// El trabajo lo hace el robot de UiPath; si no responde, se ofrece hacerlo directo.
async function botUiPath(datos, alTerminar) {
  const burbuja = botDecir('El robot de UiPath está trabajando…', 'bot', 'trabajando');
  let r;
  try {
    r = await (await fetch('/api/bot/uipath', formulario(datos))).json();
  } catch (e) {
    burbuja.remove();
    botError('No se pudo conectar con el sistema: ' + e.message);
    return botMenu(true);
  }
  burbuja.className = 'bot-msg de-bot' + (r.ok ? '' : ' error');
  burbuja.textContent = (r.texto || '').replace(/\r\n/g, '\n').replace(/^ERROR:\s*/, '');
  const pie = document.createElement('small');
  pie.textContent = r.segundos ? `Hecho por el robot de UiPath · ${r.segundos} s` : 'Robot de UiPath';
  burbuja.appendChild(pie);
  botEstadoRobot();
  if (!r.ok && !(r.texto || '').startsWith('ERROR')) {  // el robot está apagado o no respondió
    botOpciones([['Hacerlo directo (sin UiPath)', async () => {
      const t = await botApi({ ...datos, salida: 'texto' });
      if (t.startsWith('ERROR')) botError(t); else botDecir(t);
      if (alTerminar) await alTerminar(t);
      botMenu(true);
    }], ['Volver al menú', () => botMenu(true)]]);
    return;
  }
  if (alTerminar) await alTerminar(r.texto || '');
  botMenu(true);
}
async function botEstadoRobot() {
  try {
    const e = await api('/api/bot/uipath');
    $('botEstado').textContent = e.bRobot ? 'Robot de UiPath: conectado' : 'Robot de UiPath: apagado';
    return e.bRobot;
  } catch (err) { return false; }
}
async function botRefrescar(sid, texto) {
  if (texto.startsWith('ERROR') || sid !== seccionActual) return;
  if (hayCambios()) { botDecir('Tienes cambios sin guardar en la pantalla: guárdalos y recarga (F5) para ver lo que cambió el bot.'); return; }
  await cambiarSeccion();  // la pantalla muestra lo que guardó el bot
}
// Lo que se escribe: respuesta a una pregunta del bot, o un pedido con palabras (la IA lo interpreta).
function botEjecutar(r) {
  const datos = { accion: r.accion, curso: r.curso, doc: r.doc, campo: r.campo, valor: r.valor };
  if (!r.accion || r.accion === 'ninguna') { botDecir(r.mensaje || 'No entendí qué hacer. Elige una opción:'); return botMenu(true); }
  if (['curso', 'campos', 'valor', 'cambiar'].includes(r.accion) && !r.curso) return botCurso((sid) => botEjecutar({ ...r, curso: sid }));
  if (r.accion === 'campos') return botCampo(r.curso, r.doc);
  if (r.accion === 'cambiar') return r.valor ? botConfirmar(datos) : botValor(r.curso, r.doc, r.campo);
  botUiPath(datos);  // resumen, cursos, curso, valor
}
$('botForm').addEventListener('submit', async (e) => {
  e.preventDefault();
  const texto = $('botTexto').value.trim();
  if (!texto) return;
  $('botTexto').value = '';
  botDecir(texto, 'yo');
  $('botOpciones').innerHTML = '';
  if (bot.espera) { const seguir = bot.espera; bot.espera = null; return seguir(texto); }
  const burbuja = botDecir('Pensando…', 'bot', 'trabajando');
  try {
    const r = await api('/api/bot/interpretar', formulario({ texto, curso: seccionActual || '' }));
    burbuja.remove();
    if (r.error) { botError('No pude entenderlo con la IA (' + r.error + '). Usa las opciones:'); return botMenu(true); }
    botEjecutar(r);
  } catch (err) { burbuja.remove(); botError(err.message); botMenu(true); }
});
$('btnBot').addEventListener('click', async () => {
  const panel = $('bot');
  panel.hidden = !panel.hidden;
  $('btnBot').setAttribute('aria-expanded', String(!panel.hidden));
  if (panel.hidden) return;
  $('botTexto').focus();
  if ($('botMensajes').children.length) return;
  botDecir('Hola, soy AcreBot. Lo que me pidas lo hace el robot de UiPath en esta PC.');
  if (!await botEstadoRobot()) {
    botDecir('El robot de UiPath está apagado. Para encenderlo: en UiPath Assistant pulsa ▶ en «AcreBotChat» y déjalo corriendo. ' +
             'Mientras tanto, cuando pidas algo te ofreceré hacerlo directo.');
  }
  botMenu();
});
$('botCerrar').addEventListener('click', () => { $('bot').hidden = true; $('btnBot').setAttribute('aria-expanded', 'false'); });

// =================================================================== 13. al abrir: la última pestaña usada
{
  const pestana = recordado(PREF_PESTANA);
  const boton = pestana && document.querySelector(`.tabs button[data-tab="${CSS.escape(pestana)}"]`);
  if (boton && !boton.classList.contains('activo')) boton.click();
}
