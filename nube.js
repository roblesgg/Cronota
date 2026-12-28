// Sincronizar con OneDrive o Google Drive (2.14).
//
// Sin cuentas ni contraseñas en Cronota: se usa la carpeta que el programa de OneDrive o de
// Google Drive ya sincroniza en este PC. Cronota guarda ahí, en «Cronota\cronota-sync.json», una
// copia de tus tareas y horas cada vez que cambian; el programa de la nube la sube y la baja en
// tus otros PC. Cada poco, Cronota mira si el archivo lo ha cambiado otro PC y, si es así, se
// trae esos datos.
//
// Conflictos (los dos PC cambiaron cosas sin verse): manda el último que guarda, pero lo del
// otro no se pierde: se deja como «cronota-sync-conflicto-<equipo>-<fecha>.json» en la misma
// carpeta (se puede restaurar desde Ajustes como cualquier copia) y se avisa.
//
// Viajan las tareas, secciones y horas, la tarea en marcha, las sugerencias de Outlook descartadas
// y (2.14.1) los ajustes que no dependen de cada PC: tema, avisos, hora de salida, descanso de ojos,
// vínculo de Outlook... (la lista está en main.js, AJUSTES_QUE_SE_SINCRONIZAN). No viajan los de
// cada pantalla (barra, tamaños, monitor) ni la propia elección de la nube.
const fs = require('fs');
const path = require('path');
const os = require('os');

const ARCHIVO = 'cronota-sync.json';

// ── Dónde está la carpeta de cada servicio en este PC ──────────────────────────
function carpetaOneDrive() {
  const c = [process.env.OneDriveCommercial, process.env.OneDrive, process.env.OneDriveConsumer].filter(Boolean);
  for (const d of c) { try { if (fs.statSync(d).isDirectory()) return d; } catch {} }
  try {
    const casa = os.homedir();
    const d = fs.readdirSync(casa).find((n) => /^OneDrive/i.test(n) && fs.statSync(path.join(casa, n)).isDirectory());
    if (d) return path.join(casa, d);
  } catch {}
  return null;
}
function carpetaGoogleDrive() {
  // Google Drive para escritorio monta una unidad (normalmente G:) con «Mi unidad» / «My Drive».
  for (let c = 68; c <= 90; c++) {   // D: … Z:
    const raiz = String.fromCharCode(c) + ':\\';
    for (const n of ['Mi unidad', 'My Drive']) {
      const d = path.join(raiz, n);
      try { if (fs.statSync(d).isDirectory()) return d; } catch {}
    }
  }
  // Versión antigua («Copia de seguridad y sincronización»): carpeta en el perfil.
  for (const n of ['Google Drive', 'GoogleDrive']) {
    const d = path.join(os.homedir(), n);
    try { if (fs.statSync(d).isDirectory()) return d; } catch {}
  }
  return null;
}
const SERVICIOS = {
  onedrive: { nombre: 'OneDrive', carpeta: carpetaOneDrive, descarga: 'https://www.microsoft.com/microsoft-365/onedrive/download' },
  gdrive: { nombre: 'Google Drive', carpeta: carpetaGoogleDrive, descarga: 'https://www.google.com/drive/download/' },
};
function disponibles() {
  return Object.fromEntries(Object.entries(SERVICIOS).map(([k, s]) => [k, { nombre: s.nombre, carpeta: s.carpeta(), descarga: s.descarga }]));
}

// Ruta relativa segura dentro del servicio: sin salirse de él (..), sin unidad ni barra delante.
function carpetaRelativa(r) {
  const s = String(r == null ? '' : r).trim().replace(/[\\/]+/g, path.sep).replace(/^[\\/]+|[\\/]+$/g, '');
  if (!s) return 'Cronota';
  if (s === '.') return '.';
  if (path.isAbsolute(s) || /^[a-zA-Z]:/.test(s) || s.split(path.sep).some(p => p === '..')) return 'Cronota';
  return s;
}

function escribirAtomico(fichero, texto) {
  fs.mkdirSync(path.dirname(fichero), { recursive: true });
  const tmp = fichero + '.tmp';
  fs.writeFileSync(tmp, texto);
  try { fs.renameSync(tmp, fichero); }
  catch { fs.writeFileSync(fichero, texto); try { fs.unlinkSync(tmp); } catch {} }
}
function fecha(ms) {
  const d = new Date(ms), p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}`;
}

// 2.19.7: al enlazar un PC que ya tiene horas con una nube que también las tiene, se juntan.
//   - Lo que solo está en un lado, se queda.
//   - Una tarea que está en los dos (mismo id) manda la de la nube, salvo que el archivo lo escribiera
//     este mismo PC: entonces es una foto vieja de lo de aquí y manda lo de aquí (propio).
//   - Dentro de ella se suman las entradas de los dos, menos las que se pisan (la misma, corregida).
//   - Solo puede quedar una en marcha.
const esPropio = (remoto, local, equipo) => remoto.equipo === equipo && (local.tasks || []).some(l => l && remoto.tasks.some(r => r && r.id === l.id));
function unir(remoto, local, equipo) {
  const L = JSON.parse(JSON.stringify(local)), R = JSON.parse(JSON.stringify(remoto));
  const ahora = Date.now(), propio = esPropio(R, L, equipo);
  const lista = (a) => (Array.isArray(a) ? a.filter(Boolean) : []);
  const porId = (a, b) => { const r = lista(a).slice(); lista(b).forEach(x => { if (x.id != null && !r.some(y => y.id === x.id)) r.push(x); }); return r; };
  const [A, B] = propio ? [L, R] : [R, L];   // A manda
  // Lo que el archivo de este mismo PC dejó en marcha no está en marcha: aquí no corre.
  if (R.equipo === equipo) R.tasks.forEach(t => lista(t && t.entries).forEach(e => { if (e.end == null) e.end = Math.max(e.start, Number(R.guardado) || e.start); }));
  const fin = (e) => (e.end == null ? ahora : e.end);
  const mismaSub = (x, y) => (x.subId || null) === (y.subId || null);
  const tasks = porId(A.tasks, B.tasks).map(t => {
    const a = lista(A.tasks).find(x => x.id === t.id), b = lista(B.tasks).find(x => x.id === t.id);
    if (!a || !b) return t;
    const entries = lista(a.entries).slice();
    lista(b.entries).forEach(e => {
      const i = entries.findIndex(x => mismaSub(x, e) && (x.start === e.start || (x.start < fin(e) && fin(x) > e.start)));
      if (i < 0) entries.push(e);
      else if (!propio && entries[i].end == null && e.end != null && entries[i].start === e.start) entries[i] = e;   // ya se había parado
    });
    const r = { ...a, entries, subtasks: porId(a.subtasks, b.subtasks) };
    // Borrada en un lado y usada después en el otro: sigue viva.
    if (!propio && !!a.deleted !== !!b.deleted) {
      const borrada = a.deleted ? a : b, viva = a.deleted ? b : a;
      r.deleted = !lista(viva.entries).some(e => e.end == null || e.end > (Number(borrada.deletedAt) || 0));
      if (r.deleted) { r.deletedAt = borrada.deletedAt || ahora; r.purged = !!borrada.purged; } else { delete r.deletedAt; delete r.purged; }
    }
    return r;
  });
  // Una sola en marcha: la de quien la tenga activa, primero la de la nube; las demás se paran ahora.
  const abiertas = tasks.flatMap(t => lista(t.entries).filter(e => e.end == null).map(e => ({ t, e })));
  const sigue = abiertas.find(x => !x.t.deleted && x.t.id === R.activeTaskId) || abiertas.find(x => !x.t.deleted && x.t.id === L.activeTaskId) || null;
  abiertas.forEach(x => { if (x !== sigue) x.e.end = Math.max(x.e.start, ahora); });
  if (sigue) { const es = sigue.t.entries; es.splice(es.indexOf(sigue.e), 1); es.push(sigue.e); }   // la que corre, la última
  const datos = { tasks, groups: porId(A.groups, B.groups), activeTaskId: sigue ? sigue.t.id : null, activeSubId: sigue ? sigue.e.subId || null : null,
    notas: porId(A.notas, B.notas), seccionesNotas: porId(A.seccionesNotas, B.seccionesNotas), pizarrasNotas: porId(A.pizarrasNotas, B.pizarrasNotas),
    outlookDescartadas: [...new Set([...lista(R.outlookDescartadas), ...lista(L.outlookDescartadas)])].slice(-500) };
  const caja = [A.cajaFuerte, B.cajaFuerte].find(c => c && c.datos);
  if (caja) datos.cajaFuerte = caja;
  return datos;
}

// ── El sincronizador ────────────────────────────────────────────────────────────
// opciones: getEstado() → { tasks, groups, activeTaskId, activeSubId }
//           aplicar(datos)     → poner los datos de otro PC (y guardarlos sin volver a subirlos)
//           ajustes()          → objeto de ajustes (nube, nubeVersion, nubePendiente…), guardar()
//           ajustesParaSubir() → los ajustes que viajan (2.14.1)
//           aplicarAjustes(a)  → poner los ajustes de otro PC (2.14.1)
//           avisar(titulo, texto)
//           alCambiarEstado()  → para refrescar Ajustes
function crear(o) {
  const equipo = os.hostname();
  let temporizadorSubida = null, vigilante = null;
  let estado = { activo: false, servicio: null, carpeta: null, ultima: null, error: null };

  const aj = () => o.ajustes();
  // 2.14.5: la carpeta dentro de OneDrive / Google Drive la elige el usuario (por defecto «Cronota»).
  // Se guarda relativa a la raíz del servicio, así vale igual en otro PC aunque su OneDrive esté en
  // otra ruta. «.» es la raíz misma.
  const subcarpeta = () => carpetaRelativa(aj().nubeCarpeta);
  const fichero = () => estado.carpeta && path.join(estado.carpeta, subcarpeta(), ARCHIVO);

  function cambiarEstado(p) { estado = { ...estado, ...p }; try { o.alCambiarEstado && o.alCambiarEstado(); } catch {} }

  // 2.19.7: cada archivo dice qué es lo último de cada PC que ya había visto quien lo subió (visto).
  // Si no había visto lo último de este, lo de aquí se aparta antes de ponerse lo suyo.
  const visto = () => (aj().nubeVisto && typeof aj().nubeVisto === 'object' ? aj().nubeVisto : {});
  const recordar = (remoto, guardado) => { aj().nubeVisto = { ...visto(), ...(remoto.visto && typeof remoto.visto === 'object' ? remoto.visto : {}), ...(remoto.equipo ? { [remoto.equipo]: guardado } : {}) }; };

  function subir() {
    temporizadorSubida = null;
    const f = fichero(); if (!f) return;
    try {
      const e = o.getEstado();
      const guardado = Date.now();
      const ajustes = o.ajustesParaSubir ? o.ajustesParaSubir() : undefined;
      escribirAtomico(f, JSON.stringify({ cronotaSync: 2, equipo, guardado, visto: { ...visto(), [equipo]: guardado }, tasks: e.tasks, groups: e.groups, activeTaskId: e.activeTaskId || null, activeSubId: e.activeSubId || null, outlookDescartadas: e.outlookDescartadas || [], notas: e.notas || [], seccionesNotas: e.seccionesNotas || [], pizarrasNotas: e.pizarrasNotas || [], cajaFuerte: e.cajaFuerte || null, settings: ajustes }));
      aj().nubeVisto = { ...visto(), [equipo]: guardado };
      aj().nubeVersion = guardado; aj().nubePendiente = false; o.guardar();
      // 2.16: los archivos de las notas viajan aparte, a «archivos» (solo los que falten).
      if (o.archivos) { try { o.archivos.subir(path.join(path.dirname(f), 'archivos')); } catch {} }
      cambiarEstado({ ultima: guardado, error: null });
    } catch (err) { cambiarEstado({ error: 'No se pudo guardar en la carpeta: ' + String((err && err.message) || err) }); }
  }

  // Lo de un equipo, apartado en la carpeta como una copia que se puede restaurar.
  function apartar(f, que, de, cuando, d) {
    try {
      escribirAtomico(path.join(path.dirname(f), `cronota-${que}-${de}-${fecha(cuando)}.json`),
        JSON.stringify({ cronotaBackup: true, exportedAt: new Date(cuando).toISOString(), tasks: d.tasks, groups: d.groups, outlookDescartadas: d.outlookDescartadas, notas: d.notas, seccionesNotas: d.seccionesNotas, pizarrasNotas: d.pizarrasNotas, cajaFuerte: d.cajaFuerte, settings: d.settings }, null, 2));
      return true;
    } catch { return false; }
  }

  // 2.19.7: siempre se mira lo que hay antes de subir (antes, al enlazar o a los 4 s de un cambio, se
  // subía a ciegas y se pisaba lo del otro PC sin copia ni aviso).
  let ilegible = 0;
  function bajar() {
    temporizadorSubida = null;
    const f = fichero(); if (!f) return;
    let remoto = null;
    try { remoto = JSON.parse(fs.readFileSync(f, 'utf8')); } catch (err) {
      if (err && err.code === 'ENOENT') { subir(); return; }   // primera vez: se sube lo de aquí
      if (!(err instanceof SyntaxError)) return;   // sin bajar aún u ocupado: ya se mirará la próxima vez
    }
    if (!remoto || !Array.isArray(remoto.tasks) || !Array.isArray(remoto.groups)) {
      // A medio escribir: se espera. Si sigue roto un buen rato, se aparta y se sube lo de aquí.
      if (++ilegible < 5 || !aj().nubePendiente) return;
      try { fs.copyFileSync(f, f.replace(/\.json$/, '') + '-roto-' + fecha(Date.now()) + '.json'); } catch { return; }
      ilegible = 0; subir(); return;
    }
    ilegible = 0;
    const conocida = Number(aj().nubeVersion) || 0, guardado = Number(remoto.guardado) || 0;
    if (conocida && guardado === conocida) {   // nada nuevo allí
      if (remoto.equipo && remoto.equipo !== equipo && visto()[remoto.equipo] !== guardado) { aj().nubeVisto = { ...visto(), [remoto.equipo]: guardado }; o.guardar(); }   // recién actualizado desde la 2.19.6
      if (aj().nubePendiente) subir();
      return;
    }
    // Se vuelve a una nube cuyo archivo es justo el último que este PC conocía: lo de aquí ya lo incluye.
    if (!conocida && aj().nubePendiente && guardado && guardado === Number(aj().nubeUltima)) { subir(); return; }
    if (!conocida && aj().nubePendiente) {   // primera vez, y los dos tienen cosas: se juntan
      const local = JSON.parse(JSON.stringify(o.getEstado()));
      if (!apartar(f, 'antes-de-unir', equipo, Date.now(), local) || !apartar(f, 'nube-antes-de-unir', remoto.equipo || 'otro', Date.now(), remoto)) { cambiarEstado({ error: 'No se pudo guardar una copia en la carpeta antes de juntar los datos.' }); return; }
      const propio = esPropio(remoto, local, equipo);
      const dosCajas = [remoto, local].every(d => d.cajaFuerte && d.cajaFuerte.datos) && remoto.cajaFuerte.datos !== local.cajaFuerte.datos;
      o.aplicar(unir(remoto, local, equipo));
      // Ya está junto: si la subida falla, el próximo intento solo sube (no vuelve a juntar).
      recordar(remoto, guardado); aj().nubeVersion = guardado || 1; o.guardar();
      if (o.archivos) { try { o.archivos.bajar(path.join(path.dirname(f), 'archivos')); } catch {} }
      if (!propio && remoto.settings && typeof remoto.settings === 'object' && o.aplicarAjustes) o.aplicarAjustes(remoto.settings);
      o.avisar('Cronota: horas juntadas', `Lo de este equipo y lo que había en tu nube ya están juntos. En la carpeta de tu nube hay una copia de cómo estaba cada uno.${dosCajas ? ` Había dos cajas fuertes: se queda la de ${propio ? 'este equipo' : 'la nube'} y la otra está en su copia.` : ''}`);
      subir();
      return;
    }
    if (conocida && remoto.equipo === equipo) {       // lo último lo subió este PC
      if (aj().nubePendiente) { subir(); return; }
      aj().nubeVersion = remoto.guardado; o.guardar(); return;
    }
    if (aj().nubePendiente) {
      // Los dos PC cambiaron cosas: se queda lo de aquí (es lo último) y lo del otro se aparta.
      if (!apartar(f, 'sync-conflicto', remoto.equipo || 'otro', guardado || Date.now(), remoto)) return;   // sin copia no se pisa: se reintenta
      recordar(remoto, guardado);
      o.avisar('Cronota: cambios en dos equipos', `Has cambiado horas aquí y en «${remoto.equipo || 'otro equipo'}» a la vez. Se queda lo de este equipo; lo del otro está en la carpeta Cronota de tu nube por si lo necesitas (Ajustes → Restaurar copia).`);
      subir();
      return;
    }
    // Lo último de aquí no lo había visto (dos PC sin conexión, o OneDrive ha dejado un archivo viejo).
    const mia = Number(visto()[equipo]) || 0;
    const suMarca = Number(remoto.visto && remoto.visto[equipo]) || 0;   // 0: no se sabe (una versión anterior no lo apunta)
    const loVio = suMarca ? suMarca >= mia : !(guardado < conocida && conocida === mia);
    if (conocida && mia && !loVio) {
      if (!apartar(f, 'sync-conflicto', equipo, Date.now(), o.getEstado())) return;
      o.avisar('Cronota: cambios en dos equipos', `«${remoto.equipo || 'otro equipo'}» ha guardado sin tener lo último de este. Se pone lo suyo; lo de este equipo está en la carpeta Cronota de tu nube por si lo necesitas (Ajustes → Restaurar copia).`);
    }
    const datos = { tasks: remoto.tasks, groups: remoto.groups, activeTaskId: remoto.activeTaskId || null, activeSubId: remoto.activeSubId || null };
    if (Array.isArray(remoto.outlookDescartadas)) datos.outlookDescartadas = remoto.outlookDescartadas;   // una 2.14.0 no las manda
    if (Array.isArray(remoto.notas)) datos.notas = remoto.notas;   // 2.16: una versión anterior no las manda
    if (Array.isArray(remoto.seccionesNotas)) datos.seccionesNotas = remoto.seccionesNotas;
    if (Array.isArray(remoto.pizarrasNotas)) datos.pizarrasNotas = remoto.pizarrasNotas;   // 2.21
    if (remoto.cajaFuerte !== undefined) datos.cajaFuerte = remoto.cajaFuerte;
    o.aplicar(datos);
    if (o.archivos) { try { o.archivos.bajar(path.join(path.dirname(f), 'archivos')); } catch {} }
    if (remoto.settings && typeof remoto.settings === 'object' && o.aplicarAjustes) o.aplicarAjustes(remoto.settings);
    // Desde aquí este PC sabe lo mismo que ese archivo, ni más ni menos.
    aj().nubeVisto = { ...(remoto.visto && typeof remoto.visto === 'object' ? remoto.visto : {}), ...(remoto.equipo ? { [remoto.equipo]: guardado } : {}) };
    aj().nubeVersion = remoto.guardado; o.guardar();
    cambiarEstado({ ultima: remoto.guardado, error: null });
  }

  // Lo llama main.js cada vez que se guardan las tareas aquí.
  function cambioLocal() {
    if (!estado.activo) return;
    if (!aj().nubePendiente) { aj().nubePendiente = true; o.guardar(); }
    if (temporizadorSubida) clearTimeout(temporizadorSubida);
    temporizadorSubida = setTimeout(bajar, 4000);
  }

  function arrancar() {
    parar();
    const servicio = aj().nube;
    if (!servicio || !SERVICIOS[servicio]) { cambiarEstado({ activo: false, servicio: null, carpeta: null, error: null }); return; }
    const carpeta = SERVICIOS[servicio].carpeta();
    if (!carpeta) { cambiarEstado({ activo: false, servicio, carpeta: null, error: `No encuentro la carpeta de ${SERVICIOS[servicio].nombre} en este PC.` }); return; }
    cambiarEstado({ activo: true, servicio, carpeta, error: null });
    bajar();
    vigilante = setInterval(() => { if (!temporizadorSubida) bajar(); }, 60000);   // cada minuto
  }
  function parar() {
    if (vigilante) { clearInterval(vigilante); vigilante = null; }
    if (temporizadorSubida) { clearTimeout(temporizadorSubida); temporizadorSubida = null; bajar(); }
  }
  // Al cerrar la app: si quedaba algo por subir, ya.
  function alSalir() { if (temporizadorSubida) { clearTimeout(temporizadorSubida); bajar(); } }

  return {
    arrancar, parar, alSalir, cambioLocal, ahora: () => { if (estado.activo) bajar(); },
    estado: () => ({ ...estado, archivo: fichero(), subcarpeta: subcarpeta(), disponibles: disponibles(), equipo }),
  };
}

module.exports = { crear, unir, disponibles, carpetaRelativa, SERVICIOS };
