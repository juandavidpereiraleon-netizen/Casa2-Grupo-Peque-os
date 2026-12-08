/* Imitación mínima de Google Sheets / Apps Script para el MODO DEMO.
   Corre el mismo Code.gs del servidor (copiado en demo/servidor.js) con datos de ejemplo,
   guardados solo en este navegador. No se usa en la versión real. */
(function (G) {
  const CLAVE = 'casa2-grupos-demo-v4';
  let libros = {};

  const revive = (k, v) => (v && v.__d ? new Date(v.__d) : v);
  const serial = () => JSON.stringify(libros, function (k, v) {
    const o = this[k]; return o instanceof Date ? { __d: o.toISOString() } : v;
  });
  function guardar() { try { localStorage.setItem(CLAVE, serial()); } catch (e) {} }
  function cargar() { try { const s = localStorage.getItem(CLAVE); if (s) { libros = JSON.parse(s, revive); return true; } } catch (e) {} return false; }

  const p2 = n => ('0' + n).slice(-2);
  function fmt(d, f) {
    if (!(d instanceof Date)) d = new Date(d);
    return f.replace('yyyy', d.getFullYear()).replace('MM', p2(d.getMonth() + 1)).replace('dd', p2(d.getDate()))
            .replace('HH', p2(d.getHours())).replace('mm', p2(d.getMinutes()));
  }
  const vacio = v => v === '' || v == null;

  function Hoja(libro, nombre) {
    const filas = () => libro.hojas[nombre];
    const h = {
      getName: () => nombre,
      getLastRow() { const f = filas(); for (let i = f.length - 1; i >= 0; i--) if (f[i] && f[i].some(v => !vacio(v))) return i + 1; return 0; },
      getLastColumn() { let m = 0; filas().forEach(r => r && r.forEach((v, j) => { if (!vacio(v)) m = Math.max(m, j + 1); })); return m; },
      getMaxRows: () => 1000,
      getRange(r, c, nr, nc) { return Rango(filas(), r, c, nr || 1, nc || 1); },
      appendRow(v) { const n = h.getLastRow(); filas()[n] = v.slice(); },
      setFrozenRows: () => h, setRowHeight: () => h, setColumnWidth: () => h, setFrozenColumns: () => h,
    };
    return h;
  }
  function Rango(f, r, c, nr, nc) {
    const celda = (i, j) => { const fila = f[r - 1 + i] || []; const v = fila[c - 1 + j]; return vacio(v) ? '' : v; };
    const mapa = fn => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => fn(celda(i, j))));
    const R = {
      getValues: () => mapa(v => v),
      getDisplayValues: () => mapa(v => v instanceof Date ? fmt(v, 'dd/MM/yyyy') : String(v)),
      getValue: () => celda(0, 0),
      setValues(vals) { vals.forEach((fila, i) => { f[r - 1 + i] = f[r - 1 + i] || []; fila.forEach((v, j) => f[r - 1 + i][c - 1 + j] = v); }); guardar(); return R; },
      setValue(v) { return R.setValues([[v]]); },
    };
    ['setFontWeight', 'setFontColor', 'setBackground', 'setVerticalAlignment', 'setWrap', 'setNumberFormat', 'setHorizontalAlignment']
      .forEach(m => R[m] = () => R);
    return R;
  }
  function Libro(id) {
    const libro = libros[id];
    return {
      getSheetByName: n => (libro.hojas[n] ? Hoja(libro, n) : null),
      insertSheet: n => { libro.hojas[n] = []; guardar(); return Hoja(libro, n); },
      getSpreadsheetTimeZone: () => 'America/Bogota',
      getName: () => id,
    };
  }

  G.SpreadsheetApp = { openById: id => { if (!libros[id]) libros[id] = { hojas: {} }; return Libro(id); } };
  G.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
  G.CacheService = { getScriptCache: () => ({ get: () => null, put() {} }) };
  G.Utilities = {
    formatDate: (d, tz, f) => fmt(d, f),
    getUuid: () => (G.crypto && G.crypto.randomUUID ? G.crypto.randomUUID() : String(Math.random()).slice(2)),
    base64Decode: s => s, newBlob: (d, t, n) => ({ d, t, n }),
  };
  let nImg = 0;
  G.DriveApp = {
    Access: {}, Permission: {},
    getFoldersByName: () => ({ hasNext: () => true, next: () => G.DriveApp._carpeta }),
    createFolder: () => G.DriveApp._carpeta,
    _carpeta: { createFile: blob => { const id = 'demo-img-' + (++nImg) + '-' + Date.now();
      try { sessionStorage.setItem(id, 'data:' + blob.t + ';base64,' + blob.d); } catch (e) {}
      return { getId: () => id, setSharing() {} }; } },
  };
  G.ContentService = { MimeType: { JSON: 'json' }, createTextOutput: t => ({ texto: t, setMimeType() { return this; } }) };
  G.Logger = { log: () => {} };

  /* ---------- datos de ejemplo ---------- */
  const dia = n => { const d = new Date(); d.setHours(0, 0, 0, 0); d.setDate(d.getDate() + n); return d; };
  const ENC_LIDERES = ['Fecha de envío', 'Foto', '1. Nombre completo esposo', '2. Documento esposo', '3. Fecha nacimiento esposo',
    '4. Nombre esposa', '5. Documento esposa', '6. Fecha nacimiento esposa', '7. Esposo Ibli', '8. Esposa Ibli', '9. Esposo Facter',
    '10. Esposa Facter', '11. Fecha de matrimonio', '12. Dirección casa', '13. Teléfono esposo', '14. Teléfono esposa',
    '15. Correo esposo', '16. Correo esposa', '17. ¿Tienen hijos?', '18. Hijos (nombre y edad)', '19. Voluntarios 2027',
    '20. Foto juntos (enlace)', '20. ¿En qué les gustaría servir en 2027? / Propuesta', 'Rol'];
  const lider = (o, a, t1, t2, rol) => { const f = Array(ENC_LIDERES.length).fill(''); f[2] = o; f[5] = a; f[14] = t1; f[15] = t2; f[23] = rol || ''; return f; };
  const iso = d => fmt(d, 'yyyy-MM-dd');
  // n sesiones cada `cada` días desde dentro de `desde` días, en el día de la semana `dow` (0=domingo)
  function sesiones(desde, n, cada, dow, ini, fin) {
    const d = dia(desde); while (d.getDay() !== dow) d.setDate(d.getDate() + 1);
    return Array.from({ length: n }, (_, i) => { const x = new Date(d); x.setDate(x.getDate() + i * cada); return { fecha: iso(x), inicio: ini, fin }; });
  }

  G.demoSembrar = function (forzar) {
    if (!forzar && cargar()) return;
    libros = {};
    libros[ID_LIDERES] = { hojas: { Respuestas: [ENC_LIDERES,
      lider('Andrés Felipe Rojas', 'Carolina Méndez', '300 123 4567', '310 987 6543', 'Directores'),
      lider('Ricardo Salazar', 'Patricia Herrera', '301 222 3344', '301 555 6677', 'Sr'),
      lider('Juan Camilo Torres', 'Laura Gutiérrez', '320 456 7890', '315 765 4321', 'Jr'),
      lider('Mauricio Vargas', 'Natalia Ospina', '318 111 2233', '318 444 5566', 'Kids'),
      lider('Esteban Gómez', 'Mónica Ríos', '316 555 4433', '316 777 8899', 'Coord Jr'),
    ] } };
    libros[ID_CALENDARIO] = { hojas: { Temporadas: [
      ['N.º', 'Temporada', 'Fecha inicio', 'Fecha fin', 'Descripción / tema', 'Color (opcional)'],
      [1, 'Raíces', dia(-150), dia(-61), 'Firmes en la Roca: volver a lo esencial como matrimonio.', ''],
      [2, 'Gratitud', dia(-55), dia(-8), 'Un corazón agradecido en casa y en el servicio.', ''],
      [3, 'Pacto', dia(-3), dia(80), 'Unidos en un mismo sentir y un mismo propósito.', ''],
    ] } };
    const post = o => JSON.parse(doPost({ postData: { contents: JSON.stringify(o) } }).texto);
    configurar();
    SpreadsheetApp.openById(ID_LIDERES).getSheetByName('Admins').appendRow(['3001234567', 'Andrés y Carolina (demo)']);

    const s = cel => post({ accion: 'entrar', celular: cel }).sesion;
    const reg = (c1, c2, o, a) => post({ accion: 'registrar', celEsposo: c1, celEsposa: c2, esposo: o, esposa: a, autoriza: true }).sesion;
    const andres = s('3001234567'), ricardo = s('3012223344'), juan = s('3204567890'), mauricio = s('3181112233');
    s('3165554433');
    const normales = [
      reg('3112223344', '3112220000', 'Sebastián Moreno', 'Daniela Pardo'), reg('3124445566', '3124440000', 'Felipe Castro', 'Ana María Ruiz'),
      reg('3137778899', '3137770000', 'Diego Ramírez', 'Valentina López'), reg('3141231234', '3141230000', 'Camilo Herrera', 'Juliana Rincón'),
      reg('3155556666', '3155550000', 'Óscar Medina', 'Paula Andrea Gil'), reg('3167778888', '3167770000', 'Jorge Pineda', 'Marcela Duque'),
      reg('3179990000', '3179991111', 'Nicolás Prieto', 'Catalina Rey'), reg('3191112222', '3191110000', 'Luis Fernando Mora', 'Claudia Silva'),
      reg('3203334444', '3203330000', 'Andrés Quintero', 'Lina Marcela Torres'), reg('3215556677', '3215550000', 'Germán Acosta', 'Sandra Beltrán'),
    ];
    const g = (ses, d) => post(Object.assign({ accion: 'crearGrupo', grupo: d }, ses)).grupoId;
    const aprobar = id => post(Object.assign({ accion: 'revisarGrupo', grupoId: id, decision: 'aprobar' }, andres));
    const g1 = g(andres, { nombre: 'Raíces profundas', descripcion: 'Para parejas con hijos pequeños. Hablamos de cómo cuidar el matrimonio en medio de la crianza, con comida y buena conversación.',
      modalidad: 'Presencial', barrio: 'Cedritos', direccion: 'Calle 147 #12-30, apto 502, Bogotá', cupo: 6, sesiones: sesiones(1, 6, 7, 4, '19:30', '21:30') });
    const g2 = g(ricardo, { nombre: 'Matrimonios con historia', descripcion: 'Para parejas con más de 15 años de casados. Un espacio para renovar el pacto y compartir lo aprendido.',
      modalidad: 'Presencial', barrio: 'Chicó', direccion: 'Carrera 11 #94-20, Bogotá', cupo: 4, sesiones: sesiones(2, 5, 14, 2, '19:00', '21:00') });
    aprobar(g2);
    g(juan, { nombre: 'Recién casados', descripcion: 'Primeros años de matrimonio: comunicación, finanzas y fe en casa.',
      modalidad: 'Virtual', barrio: '', direccion: 'Google Meet (el link llega por WhatsApp)', cupo: 8, sesiones: sesiones(1, 4, 7, 3, '20:00', '21:00') });
    const g4 = g(mauricio, { nombre: 'Café y propósito', descripcion: 'Nos vemos algunos sábados en la mañana para tomar café y estudiar la Palabra en pareja.',
      modalidad: 'Presencial', barrio: 'Usaquén', direccion: 'Calle 120A #6-15, Bogotá', cupo: 5,
      sesiones: [].concat(sesiones(3, 2, 7, 6, '09:00', '11:00'), sesiones(31, 2, 14, 6, '09:00', '11:00')) });
    aprobar(g4);
    const ins = (ses, gid) => post(Object.assign({ accion: 'inscribirse', grupoId: gid }, ses));
    ins(normales[1], g1); ins(normales[2], g1); ins(normales[3], g1);
    ins(normales[4], g2); ins(normales[5], g2); ins(normales[6], g2); ins(normales[7], g2);
    ins(normales[8], g4);

    // Historial: un grupo de la temporada pasada
    const L = SpreadsheetApp.openById(ID_LIDERES);
    const tPasada = iso(dia(-55));
    L.getSheetByName('Grupos').appendRow(['G-0099', tPasada, 'Gratitud', andres.id, 'Directores', 'Gratitud en casa', 'Un espacio para agradecer juntos lo que Dios ha hecho en casa.', '',
      'Presencial', 'Cedritos', 'Calle 147 #12-30, Bogotá', sesiones(-52, 6, 7, 5, '19:30', '21:00').map(x => x.fecha + ' ' + x.inicio + '-' + x.fin).join('; '), 6, 'abierto', 'aprobado', '', '', andres.id, dia(-56)]);
    L.getSheetByName('Inscripciones').appendRow(['I-0099', tPasada, 'G-0099', normales[0].id, 'activa', dia(-50), 'Ellos mismos', '']);
    L.getSheetByName('Inscripciones').appendRow(['I-0098', tPasada, 'G-0099', normales[1].id, 'activa', dia(-50), 'Ellos mismos', '']);
    post(Object.assign({ accion: 'guardarFechas', temporadaId: iso(dia(-3)), crearDesde: iso(dia(-10)), inscDesde: iso(dia(-3)), inscHasta: iso(dia(20)) }, andres));
    guardar();
  };

  G.demoApi = function (cuerpo) {
    return JSON.parse(doPost({ postData: { contents: JSON.stringify(cuerpo) } }).texto);
  };
  G.demoReiniciar = function () { try { localStorage.removeItem(CLAVE); } catch (e) {} G.demoSembrar(true); };
})(typeof window !== 'undefined' ? window : globalThis);
