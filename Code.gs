/**
 * Rumbo · Organizador de viajes
 * Backend en Google Apps Script: guarda todo en esta Hoja de cálculo
 * y los archivos (tiquetes, reservas) en una carpeta de Drive.
 *
 * Instalación: ver README.md
 */

const HOJAS = {
  Viajes: ['id', 'name', 'start', 'end', 'travelers', 'baseCur', 'budget', 'rates', 'notes', 'updated'],
  Planes: ['id', 'tripId', 'kind', 'status', 'title', 'date', 'time', 'endDate', 'endTime', 'from', 'to', 'place',
    'duration', 'provider', 'code', 'cost', 'cur', 'pax', 'link', 'map', 'notes', 'files', 'updated'],
  Enlaces: ['id', 'tripId', 'title', 'cat', 'url', 'notes', 'added'],
  Documentos: ['id', 'tripId', 'fileId', 'name', 'ct', 'added']
};
const JSON_COLS = ['travelers', 'rates', 'files'];
const COLECCION = { items: 'Planes', links: 'Enlaces', docs: 'Documentos' };

/* ---------- App web ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Rumbo · Organizador de viajes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Rumbo')
    .addItem('1. Instalar hojas', 'instalar')
    .addItem('2. Cargar viaje Perú 2027', 'cargarViajePeru')
    .addSeparator()
    .addItem('Actualizar hoja Resumen', 'actualizarResumen')
    .addToUi();
}

/* ---------- Hojas ---------- */
function libro_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function hoja_(nombre) {
  const ss = libro_();
  let sh = ss.getSheetByName(nombre);
  const cols = HOJAS[nombre];
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@'); // todo como texto: fechas y horas no se transforman
    sh.getRange(1, 1, 1, cols.length).setValues([cols])
      .setFontWeight('bold').setBackground('#a80f3a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function instalar() {
  Object.keys(HOJAS).forEach(hoja_);
  const s1 = libro_().getSheetByName('Hoja 1') || libro_().getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && libro_().getSheets().length > 1) libro_().deleteSheet(s1);
  carpeta_();
  actualizarResumen();
}

function leer_(nombre) {
  const sh = hoja_(nombre);
  const v = sh.getDataRange().getDisplayValues();
  const cab = v.shift() || [];
  return v.filter(r => r[0]).map(r => {
    const o = {};
    cab.forEach((c, i) => {
      let x = r[i];
      if (JSON_COLS.indexOf(c) >= 0) { try { x = x ? JSON.parse(x) : (c === 'rates' ? {} : []); } catch (e) { x = c === 'rates' ? {} : []; } }
      o[c] = x;
    });
    return o;
  });
}

function fila_(nombre, obj) {
  return HOJAS[nombre].map(c => {
    const x = obj[c];
    if (x === undefined || x === null) return '';
    if (typeof x === 'object') return JSON.stringify(x);
    return String(x);
  });
}

function escribir_(nombre, obj) {
  const sh = hoja_(nombre);
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getDisplayValues().map(r => r[0]);
  const k = ids.indexOf(obj.id);
  const row = [fila_(nombre, obj)];
  const n = k > 0 ? k + 1 : sh.getLastRow() + 1;
  sh.getRange(n, 1, 1, row[0].length).setNumberFormat('@').setValues(row);
}

function borrarFilas_(nombre, pred) {
  const sh = hoja_(nombre);
  const datos = leer_(nombre);
  for (let i = datos.length - 1; i >= 0; i--) if (pred(datos[i])) sh.deleteRow(i + 2);
}

/* Rutas que usa la app: trips/ID, trips/ID/items/ID, trips/ID/links/ID, trips/ID/docs/ID */
function ruta_(path) {
  const p = String(path).split('/');
  if (p[0] !== 'trips') throw new Error('Ruta no válida');
  if (p.length <= 2) return { hoja: 'Viajes', id: p[1] };
  const hoja = COLECCION[p[2]];
  if (!hoja) throw new Error('Ruta no válida');
  return { hoja: hoja, tripId: p[1], id: p[3] };
}

function conBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- API para la app ---------- */
function apiGetAll() {
  return {
    trips: leer_('Viajes'),
    items: leer_('Planes'),
    links: leer_('Enlaces'),
    docs: leer_('Documentos')
  };
}

function apiSet(path, data) {
  conBloqueo_(() => {
    const r = ruta_(path);
    const o = Object.assign({}, data, { id: r.id, updated: Date.now() });
    if (r.tripId) o.tripId = r.tripId;
    escribir_(r.hoja, o);
  });
  resumenDiferido_();
  return true;
}

function apiUpdate(path, data) {
  conBloqueo_(() => {
    const r = ruta_(path);
    const actual = leer_(r.hoja).find(x => x.id === r.id);
    if (!actual) throw new Error('No existe');
    escribir_(r.hoja, Object.assign(actual, data, { updated: Date.now() }));
  });
  resumenDiferido_();
  return true;
}

function apiAdd(path, data) {
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 14);
  apiSet(path + '/' + id, data);
  return id;
}

function apiDelete(path) {
  conBloqueo_(() => {
    const r = ruta_(path);
    borrarFilas_(r.hoja, x => x.id === r.id);
    if (r.hoja === 'Viajes') ['Planes', 'Enlaces', 'Documentos'].forEach(h => borrarFilas_(h, x => x.tripId === r.id));
  });
  resumenDiferido_();
  return true;
}

/* ---------- Archivos en Drive ---------- */
function carpeta_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('CARPETA');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const archivo = DriveApp.getFileById(libro_().getId());
  const padres = archivo.getParents();
  const base = padres.hasNext() ? padres.next() : DriveApp.getRootFolder();
  const c = base.createFolder('Rumbo · Tiquetes y reservas');
  props.setProperty('CARPETA', c.getId());
  return c;
}

function apiUpload(nombre, tipo, base64) {
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), tipo, nombre);
  const f = carpeta_().createFile(blob);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return f.getId();
}

function apiTrash(id) {
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
  return true;
}

/* ---------- Hoja Resumen (estilo Excel) ---------- */
function resumenDiferido_() {
  try { actualizarResumen(); } catch (e) { console.log(e); }
}

function actualizarResumen() {
  const ss = libro_();
  let sh = ss.getSheetByName('Resumen');
  if (!sh) { sh = ss.insertSheet('Resumen', 0); }
  sh.clear();
  const viajes = leer_('Viajes'), planes = leer_('Planes');
  const TR = ['vuelo', 'bus', 'tren', 'traslado', 'barco'];
  const cat = k => ['entrada', 'excursion'].indexOf(k) >= 0 ? 3 : TR.indexOf(k) >= 0 ? 4 : k === 'comida' ? 5 : k === 'alojamiento' ? 6 : -1;
  const out = [], fmt = [];
  viajes.forEach(t => {
    const rates = t.rates || {}, base = t.baseCur || 'COP';
    const tasa = c => (!c || c === base) ? 1 : (Number(rates[c]) || 0);
    const ps = planes.filter(p => p.tripId === t.id && p.kind !== 'tarea');
    const estadias = ps.filter(p => p.kind === 'alojamiento' && p.date && p.endDate);
    out.push([t.name, '', '', '', '', '', '', '', '']); fmt.push('titulo');
    out.push(['FECHA', 'CIUDAD', 'LUGAR', 'RUTA MAPS', 'ENTS / TOURS', 'TRANSPORTE', 'ALIMENTO', 'ALOJAMIENTO', 'TOTAL ' + base]); fmt.push('cab');
    const tot = [0, 0, 0, 0, 0];
    const d0 = fecha_(t.start), d1 = fecha_(t.end);
    for (let d = d0; d && d1 && d <= d1; d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1)) {
      const k = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      const del = ps.filter(p => p.date === k).sort((a, b) => String(a.time || '99').localeCompare(String(b.time || '99')));
      const est = estadias.find(s => s.date <= k && k < s.endDate);
      const ruta = ps.find(p => TR.indexOf(p.kind) >= 0 && p.date === k && p.endDate > k);
      const trs = del.filter(p => TR.indexOf(p.kind) >= 0);
      const ciudad = est ? (est.place || est.title) : ruta ? 'En ruta a ' + (ruta.to || '') : (trs.length ? trs[trs.length - 1].to || '' : '');
      const act = del.filter(p => TR.indexOf(p.kind) < 0 && p.kind !== 'alojamiento');
      const lugar = (act.length ? act : trs).map(p => p.title).join(' · ') || 'Libre';
      const mapa = (del.find(p => /^https:\/\//.test(p.map || '')) || {}).map || 'N/A';
      const v = [0, 0, 0, 0];
      let total = 0;
      del.forEach(p => {
        const x = (Number(p.cost) || 0) * tasa(p.cur);
        const c = cat(p.kind); if (c >= 3) v[c - 3] += x; total += x;
      });
      v.forEach((x, i) => tot[i] += x); tot[4] += total;
      out.push([d, ciudad, lugar, mapa, v[0], v[1], v[2], v[3], total]); fmt.push('fila');
    }
    out.push(['TOTAL', '', '', '', tot[0], tot[1], tot[2], tot[3], tot[4]]); fmt.push('total');
    if (Number(t.budget)) { out.push(['Presupuesto', '', '', '', '', '', '', 'Disponible', Number(t.budget) - tot[4]]); fmt.push('pres'); }
    out.push(['', '', '', '', '', '', '', '', '']); fmt.push('');
  });
  if (!out.length) { sh.getRange(1, 1).setValue('Aún no hay viajes. Usa el menú Rumbo → Cargar viaje.'); return; }
  sh.getRange(1, 1, out.length, 9).setValues(out);
  fmt.forEach((f, i) => {
    const r = sh.getRange(i + 1, 1, 1, 9);
    if (f === 'titulo') r.setFontSize(14).setFontWeight('bold').setFontColor('#a80f3a');
    if (f === 'cab') r.setFontWeight('bold').setBackground('#a80f3a').setFontColor('#ffffff').setHorizontalAlignment('center');
    if (f === 'fila') { sh.getRange(i + 1, 1).setNumberFormat('d "de" mmmm "de" yyyy'); sh.getRange(i + 1, 5, 1, 5).setNumberFormat('#,##0'); if (i % 2) r.setBackground('#f6efe7'); }
    if (f === 'total' || f === 'pres') { r.setFontWeight('bold').setBackground('#f6efe7'); sh.getRange(i + 1, 5, 1, 5).setNumberFormat('#,##0'); }
  });
  sh.setColumnWidth(1, 170); sh.setColumnWidth(2, 170); sh.setColumnWidth(3, 320); sh.setColumnWidth(4, 180);
  for (let c = 5; c <= 9; c++) sh.setColumnWidth(c, 120);
}

function fecha_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}

/* ---------- Datos iniciales: Perú 2027 ---------- */
function cargarViajePeru() {
  instalar();
  const T = 'peru-2027';
  if (leer_('Viajes').some(v => v.id === T)) {
    SpreadsheetApp.getUi().alert('El viaje Perú 2027 ya está cargado.');
    return;
  }
  escribir_('Viajes', {
    id: T, name: 'Perú 2027', start: '2027-04-30', end: '2027-05-16', travelers: ['Viajero 1', 'Viajero 2'],
    baseCur: 'COP', budget: 14500000, rates: {}, updated: Date.now(),
    notes: 'Equipaje: morral + maleta de cabina de hasta 10 kg por persona. Hospedaje: habitaciones privadas, preferiblemente con baño propio. Humantay y Vinicunca son exigentes por la altitud: no hacerlas si aparecen síntomas de mal de altura.'
  });
  const BUS = 'Cruz del Sur / Oltursa / Civa', CDS = 'https://www.cruzdelsur.com.pe/pasajes/', PR = 'https://www.perurail.com/es/';
  // [id, tipo, estado, título, fecha, hora, horaFin, desde, hasta, lugar, proveedor, enlace, notas, fechaFin]
  const P = [
    ['v01', 'vuelo', 'reservado', 'Vuelo Medellín → Lima', '2027-04-30', '', '', 'Medellín', 'Lima', '', '', '', 'Vuelo nocturno (ideal 18:00–23:59). Maleta de cabina 10 kg + artículo personal por persona.'],
    ['t01', 'traslado', 'pendiente', 'Traslado aeropuerto → alojamiento en Lima', '2027-05-01', '', '', 'Aeropuerto Lima', 'Alojamiento', '', '', '', 'Solo si no está incluido en el alojamiento.'],
    ['p01', 'otro', 'reservado', 'Miraflores, malecón y Parque del Amor', '2027-05-01', '14:00', '18:00', '', '', 'Miraflores, Lima', '', '', 'Si el horario de llegada lo permite.'],
    ['b01', 'bus', 'pendiente', 'Bus Lima → Ica', '2027-05-02', '08:00', '12:00', 'Lima', 'Ica', '', BUS, CDS, 'Horario orientativo (salida 08:00–12:00).'],
    ['t02', 'traslado', 'pendiente', 'Traslado Ica → Huacachina', '2027-05-02', '12:30', '', 'Ica', 'Huacachina', '', '', '', ''],
    ['p02', 'otro', 'reservado', 'Oasis y atardecer en las dunas', '2027-05-02', '', '', '', '', 'Huacachina', '', '', ''],
    ['e01', 'excursion', 'pendiente', 'Buggies y sandboard', '2027-05-03', '09:00', '12:00', '', '', 'Huacachina', '', '', 'Confirmar duración, equipo de seguridad, punto de salida y si incluye el acceso a las dunas. Pedir razón social/RUC, política de cancelación y comprobante.'],
    ['b02', 'bus', 'pendiente', 'Bus Ica → Lima', '2027-05-03', '15:00', '20:30', 'Ica', 'Lima', '', BUS, CDS, 'Horario orientativo.'],
    ['v02', 'vuelo', 'reservado', 'Vuelo Lima → Cusco', '2027-05-04', '', '', 'Lima', 'Cusco', '', '', '', 'Ideal 08:00–11:00. Con equipaje de cabina. Al llegar: descanso y actividades suaves.'],
    ['t03', 'traslado', 'pendiente', 'Traslado aeropuerto → alojamiento en Cusco', '2027-05-04', '', '', 'Aeropuerto Cusco', 'Alojamiento', '', '', '', ''],
    ['p03', 'otro', 'reservado', 'Centro histórico de Cusco, ritmo suave', '2027-05-05', '09:00', '16:00', '', '', 'Plaza de Armas, Catedral, San Blas', '', '', 'Día de aclimatación. Entradas individuales solo si desean ingresar a sitios de pago.'],
    ['e02', 'excursion', 'pendiente', 'Valle Sagrado → Ollantaytambo', '2027-05-06', '07:00', '', 'Cusco', 'Ollantaytambo', '', '', '', 'Incluir Pisac si los tiempos lo permiten. Debe terminar en Ollantaytambo.'],
    ['n01', 'entrada', 'pendiente', 'Boleto Turístico del Cusco / entradas arqueológicas', '2027-05-06', '', '', '', '', '', '', '', 'Según el recorrido del Valle Sagrado.'],
    ['r01', 'tren', 'pendiente', 'Tren Ollantaytambo → Aguas Calientes', '2027-05-07', '07:30', '', 'Ollantaytambo', 'Aguas Calientes', '', 'PeruRail / Inca Rail', PR, 'Ideal 07:30–09:30. Comparar Vistadome y Vistadome Observatory. No incluye entrada ni bus Consettur.'],
    ['n02', 'entrada', 'pendiente', 'Entrada a Machu Picchu', '2027-05-08', '08:00', '', '', '', 'Machu Picchu', 'Ministerio de Cultura', 'https://tuboleto.cultura.pe/llaqta_machupicchu', 'Elegir circuito y horario (ideal 08:00–09:00). Comprar en cuanto abran la venta de mayo 2027.'],
    ['b03', 'bus', 'pendiente', 'Bus Consettur subida y bajada', '2027-05-08', '07:15', '', 'Aguas Calientes', 'Machu Picchu', '', 'Consettur', 'https://consettur.com/', 'Se compra aparte del tren y de la entrada. Hora según el turno de ingreso.'],
    ['r02', 'tren', 'pendiente', 'Tren Aguas Calientes → Ollantaytambo', '2027-05-08', '14:30', '', 'Aguas Calientes', 'Ollantaytambo', '', 'PeruRail / Inca Rail', PR, 'Ideal 14:30–17:00. No comprar muy tarde: luego sigue el traslado por carretera a Cusco.'],
    ['t04', 'traslado', 'pendiente', 'Traslado Ollantaytambo → Cusco', '2027-05-08', '', '', 'Ollantaytambo', 'Cusco', '', '', '', ''],
    ['b04', 'bus', 'pendiente', 'Bus Cusco → Puno', '2027-05-09', '07:00', '', 'Cusco', 'Puno', '', BUS, '', 'Ideal salir entre 07:00 y 15:00. Luego traslado terminal → alojamiento.'],
    ['e03', 'excursion', 'pendiente', 'Uros y Taquile en lancha', '2027-05-10', '08:00', '16:00', '', '', 'Lago Titicaca, desde Puno', '', '', 'Confirmar hora real de regreso, transporte, guía, almuerzo y aportes comunitarios.'],
    ['b05', 'bus', 'pendiente', 'Bus nocturno Puno → Cusco', '2027-05-10', '21:00', '', 'Puno', 'Cusco', '', BUS, '', 'Salida 21:00–22:30. No comprar hasta confirmar a qué hora termina la excursión a Taquile.', '2027-05-11'],
    ['p04', 'otro', 'reservado', 'Llegada y descanso en Cusco', '2027-05-11', '', '', '', '', 'Cusco', '', '', 'Día de recuperación del viaje nocturno.'],
    ['e04', 'excursion', 'pendiente', 'Laguna Humantay', '2027-05-12', '04:00', '18:00', '', '', 'Desde Cusco', '', '', 'Recogida aprox. 04:00–05:00. Confirmar transporte, desayuno, almuerzo, guía, entrada y asistencia en la caminata.'],
    ['p05', 'otro', 'reservado', 'Día libre de recuperación', '2027-05-13', '', '', '', '', 'Cusco', '', '', 'Actividades suaves; no programar otra excursión de altura.'],
    ['e05', 'excursion', 'pendiente', 'Vinicunca, Montaña de 7 Colores', '2027-05-14', '03:30', '17:30', '', '', 'Desde Cusco', '', '', 'Recogida aprox. 03:30–04:30. Confirmar transporte, alimentación, guía, entradas y opción de alquilar caballo.'],
    ['v03', 'vuelo', 'reservado', 'Vuelo Cusco → Lima', '2027-05-15', '', '', 'Cusco', 'Lima', '', '', '', 'Ideal 09:00–13:00. Noche en Lima para proteger la conexión internacional.'],
    ['v04', 'vuelo', 'reservado', 'Vuelo Lima → Medellín', '2027-05-16', '', '', 'Lima', 'Medellín', '', '', '', 'Llegar al aeropuerto 3 horas antes.'],
    ['s01', 'alojamiento', 'pendiente', 'Alojamiento en Lima', '2027-05-01', '', '', '', '', 'Lima (Miraflores)', '', '', 'Habitación privada, preferiblemente con baño propio.', '2027-05-02'],
    ['s02', 'alojamiento', 'pendiente', 'Alojamiento en Huacachina', '2027-05-02', '', '', '', '', 'Huacachina', '', '', '', '2027-05-03'],
    ['s03', 'alojamiento', 'pendiente', 'Alojamiento en Lima', '2027-05-03', '', '', '', '', 'Lima', '', '', '', '2027-05-04'],
    ['s04', 'alojamiento', 'pendiente', 'Alojamiento en Cusco (2 noches)', '2027-05-04', '', '', '', '', 'Cusco', '', '', '', '2027-05-06'],
    ['s05', 'alojamiento', 'pendiente', 'Alojamiento en Ollantaytambo', '2027-05-06', '', '', '', '', 'Ollantaytambo', '', '', '', '2027-05-07'],
    ['s06', 'alojamiento', 'pendiente', 'Alojamiento en Aguas Calientes', '2027-05-07', '', '', '', '', 'Aguas Calientes', '', '', '', '2027-05-08'],
    ['s07', 'alojamiento', 'pendiente', 'Alojamiento en Cusco', '2027-05-08', '', '', '', '', 'Cusco', '', '', '', '2027-05-09'],
    ['s08', 'alojamiento', 'pendiente', 'Alojamiento en Puno', '2027-05-09', '', '', '', '', 'Puno', '', '', 'La noche del 10 de mayo se duerme en el bus.', '2027-05-10'],
    ['s09', 'alojamiento', 'pendiente', 'Alojamiento en Cusco (4 noches)', '2027-05-11', '', '', '', '', 'Cusco', '', '', '', '2027-05-15'],
    ['s10', 'alojamiento', 'pendiente', 'Alojamiento en Lima', '2027-05-15', '', '', '', '', 'Lima', '', '', '', '2027-05-16'],
    ['k01', 'tarea', 'pendiente', 'Seguro de viaje con cobertura de altura y evacuación', '', '', '', '', '', '', '', '', ''],
    ['k02', 'tarea', 'pendiente', 'Verificar documento de identidad y requisitos migratorios', '', '', '', '', '', '', '', '', ''],
    ['k03', 'tarea', 'pendiente', 'Revisar vacunas y recomendaciones médicas', '', '', '', '', '', '', '', 'https://www.peru.travel/es/datos-utiles/salud', '']
  ];
  const sinPax = ['p01', 'p02', 'p03', 'p04', 'p05', 'k02', 'k03'];
  const filasP = P.map(a => fila_('Planes', {
    id: a[0], tripId: T, kind: a[1], status: a[2], title: a[3], date: a[4], time: a[5], endTime: a[6],
    from: a[7], to: a[8], place: a[9], provider: a[10], link: a[11], notes: a[12], endDate: a[13] || '',
    cost: 0, cur: 'COP', pax: sinPax.indexOf(a[0]) >= 0 ? '' : 2, files: [], updated: Date.now()
  }));
  const shP = hoja_('Planes');
  shP.getRange(shP.getLastRow() + 1, 1, filasP.length, filasP[0].length).setNumberFormat('@').setValues(filasP);

  const L = [
    ['l1', 'PeruRail', 'Trenes', PR, 'Comparar Expedition, Vistadome y Vistadome Observatory'],
    ['l2', 'Entradas oficiales a Machu Picchu', 'Machu Picchu', 'https://tuboleto.cultura.pe/llaqta_machupicchu', 'Ministerio de Cultura: fecha, circuito y horario'],
    ['l3', 'Consettur', 'Machu Picchu', 'https://consettur.com/', 'Bus Aguas Calientes ↔ Machu Picchu'],
    ['l4', 'Cruz del Sur – pasajes', 'Buses', CDS, 'Lima–Ica, Ica–Lima, Cusco–Puno, Puno–Cusco'],
    ['l5', 'Oltursa', 'Buses', 'https://www.oltursa.pe/', 'Rutas interprovinciales'],
    ['l6', 'Civa', 'Buses', 'https://www.civa.com.pe/', 'Trayectos y horarios'],
    ['l7', 'Perú Travel – turismo oficial', 'Agencias y salud', 'https://www.peru.travel/es', 'Verificar agencias formales'],
    ['l8', 'MINCETUR – formalidad turística', 'Agencias y salud', 'https://www.gob.pe/mincetur', 'Ministerio de Comercio Exterior y Turismo'],
    ['l9', 'Perú Travel – salud y vacunas', 'Agencias y salud', 'https://www.peru.travel/es/datos-utiles/salud', 'Recomendaciones de vacunas']
  ];
  const filasL = L.map(a => fila_('Enlaces', { id: a[0], tripId: T, title: a[1], cat: a[2], url: a[3], notes: a[4], added: Date.now() }));
  const shL = hoja_('Enlaces');
  shL.getRange(shL.getLastRow() + 1, 1, filasL.length, filasL[0].length).setNumberFormat('@').setValues(filasL);

  actualizarResumen();
  SpreadsheetApp.getUi().alert('Listo: Perú 2027 cargado con ' + P.length + ' planes y ' + L.length + ' enlaces.');
}
