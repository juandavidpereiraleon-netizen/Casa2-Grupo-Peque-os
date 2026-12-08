/**
 * GRUPOS PEQUEÑOS CASA2 — servidor de la app
 *
 * Proyecto de Apps Script NUEVO e independiente: no toca el formulario de Liderazgo
 * ni el calendario, solo los lee.
 *
 *  - Lee la base de líderes (hoja "Respuestas" del Sheet de Liderazgo): nombres, celulares y Rol.
 *  - Lee las temporadas (hoja "Temporadas" del Sheet del Calendario).
 *  - Crea en el Sheet de Liderazgo cinco pestañas nuevas:
 *        Parejas · Grupos · Inscripciones · Fechas temporadas · Admins
 *
 * ROLES (salen de la columna "Rol" de la base de Liderazgo, sin nada escrito fijo aquí):
 *  - "Jr", "Sr", "Kids", "Tmt", "School", "Enlace"…   → líderes de esa área: crean grupos.
 *  - "Coord Jr", "Coord Kids"…                         → coordinadores: aprueban los grupos de su área.
 *  - "Directores"                                      → aprueban grupos de cualquier área.
 *  - Pestaña "Admins" (celulares)                      → ven todo y aprueban todo.
 *  Si mañana agregan "Logística" y "Coord Logística", funciona sin tocar el código.
 *  Una celda puede tener varios roles separados por coma: "Jr, Coord Kids".
 *
 * FECHAS de cada temporada (las ponen los admins desde la app, o a mano en "Fechas temporadas"):
 *    Crear grupos desde · Inscripciones desde · Inscripciones y cambios hasta
 *    Si una fecha está vacía, esa parte queda abierta.
 *
 * Pasos:
 *  1) Pega abajo el ID de cada Sheet (lo que va entre /d/ y /edit en el link).
 *  2) Ejecuta "configurar" una vez y acepta los permisos (revisa que no salga ningún error).
 *  3) En la pestaña "Admins" escribe el celular y el nombre de cada administrador.
 *  4) Implementar → Nueva implementación → Aplicación web
 *        Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
 *     y copia el link /exec en la app (index.html → SCRIPT_URL).
 *
 * No cambies el orden de las columnas de las pestañas nuevas.
 * No cambies la "Fecha inicio" de una temporada que ya tenga grupos: esa fecha es su identificador.
 */

const ID_LIDERES    = 'PEGA_AQUI_EL_ID_DEL_SHEET_DE_LIDERAZGO';
const ID_CALENDARIO = 'PEGA_AQUI_EL_ID_DEL_SHEET_DEL_CALENDARIO';

const HOJA_LIDERES = 'Respuestas';
const HOJA_TEMPORADAS = 'Temporadas';
const CARPETA_IMAGENES = 'Grupos Casa2 - Imágenes';
const TZ = 'America/Bogota';

const TABLAS = {
  parejas: { nombre: 'Parejas',
    enc:    ['ID', 'Esposo', 'Esposa', 'Celular esposo', 'Celular esposa', 'Fecha registro', 'Autorización de datos', 'Token (no tocar)', 'Celulares anteriores'],
    claves: ['id', 'esposo', 'esposa', 'cel', 'cel2', 'registro', 'autoriza', 'token', 'anteriores'],
    texto:  ['cel', 'cel2', 'anteriores'] },
  grupos: { nombre: 'Grupos',
    enc:    ['ID', 'Temporada (fecha inicio)', 'Temporada', 'Líder (ID pareja)', 'Área', 'Nombre', 'Descripción', 'Imagen (ID Drive)',
             'Modalidad', 'Barrio', 'Dirección', 'Sesiones (fecha hora inicio-fin)', 'Cupo (parejas)', 'Inscripciones',
             'Aprobación', 'Cambios por aprobar (no tocar)', 'Nota del coordinador', 'Revisado por', 'Creado'],
    claves: ['id', 'temporada', 'temporadaNombre', 'lider', 'area', 'nombre', 'descripcion', 'imagen',
             'modalidad', 'barrio', 'direccion', 'sesiones', 'cupo', 'estado',
             'aprobacion', 'cambios', 'nota', 'revisadoPor', 'creado'],
    texto:  ['temporada', 'sesiones', 'cambios'] },
  insc: { nombre: 'Inscripciones',
    enc:    ['ID', 'Temporada (fecha inicio)', 'Grupo (ID)', 'Pareja (ID)', 'Estado', 'Fecha', 'Agregada por', 'Fecha salida'],
    claves: ['id', 'temporada', 'grupo', 'pareja', 'estado', 'fecha', 'agregadaPor', 'salida'],
    texto:  ['temporada'] },
  fechas: { nombre: 'Fechas temporadas',
    enc:    ['Temporada (fecha inicio)', 'Temporada', 'Crear grupos desde', 'Inscripciones desde', 'Inscripciones y cambios hasta'],
    claves: ['temporada', 'nombre', 'crearDesde', 'inscDesde', 'inscHasta'],
    texto:  ['temporada'] },
  admins: { nombre: 'Admins',
    enc:    ['Celular', 'Nombre'],
    claves: ['cel', 'nombre'],
    texto:  ['cel'] },
};

// Campos del grupo que pasan por aprobación
const CAMPOS_GRUPO = ['nombre', 'descripcion', 'imagen', 'modalidad', 'barrio', 'direccion', 'sesiones', 'cupo'];

/* =================== CONFIGURAR (una sola vez) =================== */
function configurar() {
  // Revisión: que cada ID sea del Sheet correcto
  const lid = SpreadsheetApp.openById(ID_LIDERES), cal = SpreadsheetApp.openById(ID_CALENDARIO);
  if (!lid.getSheetByName(HOJA_LIDERES)) {
    if (lid.getSheetByName(HOJA_TEMPORADAS)) throw new Error('Los IDs están al revés: intercambia ID_LIDERES e ID_CALENDARIO.');
    throw new Error('El Sheet de ID_LIDERES no tiene la pestaña "' + HOJA_LIDERES + '". Revisa el ID.');
  }
  if (!cal.getSheetByName(HOJA_TEMPORADAS)) throw new Error('El Sheet de ID_CALENDARIO no tiene la pestaña "' + HOJA_TEMPORADAS + '". Revisa el ID.');
  Logger.log('Sheet de Liderazgo: ' + lid.getName() + ' · Sheet del Calendario: ' + cal.getName());
  Object.keys(TABLAS).forEach(k => hoja_(TABLAS[k]));
  carpeta_();
  const t = temporadas_(true);
  const l = lideres_();
  Logger.log('Listo. Pestañas creadas. Temporadas en el calendario: ' + t.length);
  Logger.log('Parejas en la base de Liderazgo: ' + l.lista.length);
  const roles = {}; l.lista.forEach(x => { if (x.rol) roles[x.rol] = (roles[x.rol] || 0) + 1; });
  Logger.log('Roles encontrados: ' + JSON.stringify(roles));
}

/* =================== ENTRADA =================== */
function doGet() {
  return json_({ ok: true, estado: 'Grupos Casa2 activo' });
}

const SOLO_LECTURA = ['estado', 'buscar', 'adminTemporada'];

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Solicitud inválida' }); }
  const escribe = SOLO_LECTURA.indexOf(p.accion) === -1;
  const lock = LockService.getScriptLock();
  if (escribe) lock.waitLock(30000);
  try {
    const fn = ACCIONES[p.accion];
    if (!fn) return json_({ ok: false, error: 'Acción desconocida' });
    return json_(fn(p));
  } catch (err) {
    const msg = err && err.message ? err.message : String(err);
    return json_({ ok: false, error: msg, sesion: msg === 'SESION' ? false : undefined });
  } finally {
    if (escribe) lock.releaseLock();
  }
}

const ACCIONES = {

  /** Paso 1: escriben un celular (del esposo o de la esposa). */
  entrar(p) {
    const cel = normCel_(p.celular);
    if (cel.length !== 10) throw new Error('Escriba un número de celular de 10 dígitos.');
    let pareja = buscarPorCel_(cel);
    if (!pareja) {
      const lid = lideres_().porCel[cel];
      if (!lid) return { ok: true, nuevo: true };
      // Está en la base de Liderazgo pero nunca había entrado: se crea su perfil solo
      pareja = crearPareja_({ esposo: lid.esposo, esposa: lid.esposa, cel: lid.telEsposo, cel2: lid.telEsposa,
                              autoriza: 'Formulario de Liderazgo' });
    }
    return conSesion_(pareja);
  },

  /** Paso 2 (solo si son nuevos): nombres y celulares de los dos. */
  registrar(p) {
    const esposo = limpiaTexto_(p.esposo, 80), esposa = limpiaTexto_(p.esposa, 80);
    const cel = normCel_(p.celEsposo), cel2 = normCel_(p.celEsposa);
    if (!esposo || !esposa) throw new Error('Escriban los dos nombres completos.');
    if (cel.length !== 10 || cel2.length !== 10) throw new Error('Escriban los dos celulares, de 10 dígitos cada uno.');
    if (cel === cel2) throw new Error('Los dos celulares no pueden ser el mismo.');
    if (!p.autoriza) throw new Error('Para continuar deben autorizar el uso de sus datos.');
    const ya = buscarPorCel_(cel) || buscarPorCel_(cel2);
    if (ya) throw new Error('Uno de esos números ya está registrado con ' + primer_(ya.esposo) + ' y ' + primer_(ya.esposa) + '. Entren con ese número.');
    const lid = lideres_().porCel;
    if (lid[cel] || lid[cel2]) throw new Error('Ustedes ya están en la base de Liderazgo. Entren con su número y la app los reconoce.');
    return conSesion_(crearPareja_({ esposo, esposa, cel, cel2, autoriza: 'Sí (app)' }));
  },

  /** Recuperar perfil cuando cambiaron de número: buscar por nombre. */
  buscar(p) {
    const q = normTexto_(p.texto);
    if (q.length < 3) return { ok: true, resultados: [] };
    const palabras = q.split(/\s+/);
    const res = leer_(TABLAS.parejas).filter(x => {
      const t = normTexto_(x.esposo + ' ' + x.esposa);
      return palabras.every(w => t.indexOf(w) > -1);
    }).slice(0, 6).map(x => ({ id: x.id, esposo: x.esposo, esposa: x.esposa, cel: oculta_(x.cel), cel2: oculta_(x.cel2) }));
    return { ok: true, resultados: res };
  },

  /** Cambiar el número del esposo o de la esposa. */
  cambiarCelular(p) {
    const cel = normCel_(p.celular);
    if (cel.length !== 10) throw new Error('Escriban el número nuevo de 10 dígitos.');
    const quien = p.quien === 'esposa' ? 'cel2' : 'cel';
    const parejas = leer_(TABLAS.parejas);
    const pareja = parejas.find(x => x.id === p.parejaId);
    if (!pareja) throw new Error('No encontramos ese perfil.');
    const otra = parejas.find(x => x.id !== pareja.id && (x.cel === cel || x.cel2 === cel));
    if (otra) throw new Error('Ese número ya está registrado con otra pareja.');
    if (pareja[quien === 'cel' ? 'cel2' : 'cel'] === cel) throw new Error('Ese número ya es el del otro esposo.');
    if (pareja[quien] !== cel) {
      pareja.anteriores = [pareja.anteriores, pareja[quien]].filter(Boolean).join(', ');
      pareja[quien] = cel;
    }
    pareja.token = Utilities.getUuid();
    guardar_(TABLAS.parejas, pareja);
    return conSesion_(pareja);
  },

  estado(p) {
    const yo = auth_(p);
    return { ok: true, estado: armarEstado_(yo) };
  },

  /* ---------- grupos ---------- */
  crearGrupo(p) {
    const yo = auth_(p);
    const ctx = contexto_(yo);
    if (!ctx.esLider && !ctx.esAdmin) throw new Error('Solo los líderes pueden crear grupos.');
    const temp = ctx.activa;
    if (!temp) throw new Error('No hay una temporada abierta en el calendario.');
    if (!temp.fases.puedeCrear && !ctx.apruebaTodo) throw new Error('Los grupos se pueden crear a partir del ' + fechaTexto_(temp.fases.crearDesde) + '.');
    const g = validarGrupo_(p.grupo, temp);
    g.imagen = p.imagen ? guardarImagen_(p.imagen, g.nombre) : '';
    Object.assign(g, {
      id: siguienteId_(TABLAS.grupos, 'G-'), temporada: temp.id, temporadaNombre: temp.nombre,
      lider: yo.id, area: ctx.area, estado: 'abierto', creado: new Date(), cambios: '', nota: '',
      aprobacion: ctx.apruebaTodo ? 'aprobado' : 'pendiente', revisadoPor: ctx.apruebaTodo ? yo.id : '',
    });
    agregar_(TABLAS.grupos, g);
    return { ok: true, grupoId: g.id, aprobado: g.aprobacion === 'aprobado',
             coordinadores: coordinadoresDe_(g.area), estado: armarEstado_(yo) };
  },

  /** Si el grupo ya estaba aprobado, los cambios quedan esperando aprobación. */
  editarGrupo(p) {
    const yo = auth_(p);
    const ctx = contexto_(yo);
    const g = grupoEditable_(yo, ctx, p.grupoId);
    const temp = ctx.temporadas.find(t => t.id === g.temporada) || ctx.activa;
    const nuevo = validarGrupo_(p.grupo, temp);
    const actualImg = g.cambios ? (JSON.parse(g.cambios).imagen) : g.imagen;
    nuevo.imagen = p.imagen ? guardarImagen_(p.imagen, nuevo.nombre) : (p.quitarImagen ? '' : (actualImg != null ? actualImg : g.imagen));
    const aprueba = ctx.apruebaTodo || (puedeAprobar_(ctx, g, yo) && g.lider !== yo.id);
    if (g.aprobacion === 'aprobado' && !aprueba) {
      const iguales = CAMPOS_GRUPO.every(k => String(nuevo[k]) === String(g[k]));
      g.cambios = iguales ? '' : JSON.stringify(nuevo);
      g.nota = '';
    } else {
      CAMPOS_GRUPO.forEach(k => g[k] = nuevo[k]);
      g.cambios = '';
      g.nota = '';
      g.aprobacion = aprueba ? 'aprobado' : 'pendiente';
      if (aprueba) g.revisadoPor = yo.id;
    }
    guardar_(TABLAS.grupos, g);
    return { ok: true, enRevision: !!g.cambios || g.aprobacion === 'pendiente',
             coordinadores: coordinadoresDe_(g.area), estado: armarEstado_(yo) };
  },

  /** Coordinador: aprobar o rechazar un grupo nuevo o sus cambios. */
  revisarGrupo(p) {
    const yo = auth_(p);
    const ctx = contexto_(yo);
    const g = leer_(TABLAS.grupos).find(x => x.id === p.grupoId);
    if (!g) throw new Error('Ese grupo ya no existe.');
    if (!puedeAprobar_(ctx, g, yo)) throw new Error('Este grupo lo aprueba la coordinación de ' + (g.area || 'Directores') + '.');
    if (g.lider === yo.id && !ctx.esAdmin) throw new Error('No pueden aprobar su propio grupo.');
    const nota = limpiaTexto_(p.nota, 400);
    if (p.decision === 'aprobar') {
      if (g.cambios) { const c = JSON.parse(g.cambios); CAMPOS_GRUPO.forEach(k => { if (k in c) g[k] = c[k]; }); }
      g.cambios = ''; g.aprobacion = 'aprobado'; g.nota = nota;
    } else {
      if (!nota) throw new Error('Escriban al líder por qué no se aprueba, para que lo pueda corregir.');
      if (g.cambios) { g.cambios = ''; g.nota = 'Cambios no aprobados: ' + nota; }
      else { g.aprobacion = 'rechazado'; g.nota = nota; }
    }
    g.revisadoPor = yo.id;
    guardar_(TABLAS.grupos, g);
    const l = leer_(TABLAS.parejas).find(x => x.id === g.lider) || {};
    return { ok: true, lider: { esposo: l.esposo, esposa: l.esposa, cel: l.cel, cel2: l.cel2 }, estado: armarEstado_(yo) };
  },

  /** Abrir o cerrar inscripciones de un grupo. */
  estadoGrupo(p) {
    const yo = auth_(p);
    const g = grupoEditable_(yo, contexto_(yo), p.grupoId);
    g.estado = p.estado === 'cerrado' ? 'cerrado' : 'abierto';
    guardar_(TABLAS.grupos, g);
    return { ok: true, estado: armarEstado_(yo) };
  },

  /* ---------- inscripciones ---------- */
  inscribirse(p) {
    const yo = auth_(p);
    const ctx = contexto_(yo);
    const g = leer_(TABLAS.grupos).find(x => x.id === p.grupoId);
    if (!g || g.aprobacion !== 'aprobado') throw new Error('Ese grupo no está disponible.');
    if (!ctx.activa || g.temporada !== ctx.activa.id) throw new Error('Este grupo no es de la temporada actual.');
    revisarInscripciones_(ctx.activa);
    if (g.lider === yo.id) throw new Error('Ustedes son los líderes de este grupo.');
    if (g.estado === 'cerrado') throw new Error('Este grupo cerró sus inscripciones.');
    const insc = leer_(TABLAS.insc);
    const activos = insc.filter(i => i.grupo === g.id && i.estado === 'activa');
    if (activos.some(i => i.pareja === yo.id)) return { ok: true, estado: armarEstado_(yo) };
    if (activos.length >= Number(g.cupo)) throw new Error('Este grupo ya está lleno.');
    retirarDeTemporada_(insc, yo.id, g.temporada);
    agregar_(TABLAS.insc, { id: siguienteId_(TABLAS.insc, 'I-'), temporada: g.temporada, grupo: g.id,
      pareja: yo.id, estado: 'activa', fecha: new Date(), agregadaPor: 'Ellos mismos', salida: '' });
    return { ok: true, estado: armarEstado_(yo) };
  },

  salir(p) {
    const yo = auth_(p);
    const ctx = contexto_(yo);
    if (ctx.activa) revisarInscripciones_(ctx.activa);
    leer_(TABLAS.insc).filter(i => i.grupo === p.grupoId && i.pareja === yo.id && i.estado === 'activa')
      .forEach(i => { i.estado = 'retirada'; i.salida = new Date(); guardar_(TABLAS.insc, i); });
    return { ok: true, estado: armarEstado_(yo) };
  },

  /** El líder mete una pareja a mano (aunque el grupo esté lleno, cerrado o pasada la fecha límite). */
  agregarPareja(p) {
    const yo = auth_(p);
    const g = grupoEditable_(yo, contexto_(yo), p.grupoId);
    const cel = normCel_(p.celular);
    if (cel.length !== 10) throw new Error('Escriba un celular de 10 dígitos.');
    let pareja = buscarPorCel_(cel);
    if (!pareja) {
      const lid = lideres_().porCel[cel];
      if (lid) pareja = crearPareja_({ esposo: lid.esposo, esposa: lid.esposa, cel: lid.telEsposo, cel2: lid.telEsposa, autoriza: 'Formulario de Liderazgo' });
    }
    if (!pareja) {
      const esposo = limpiaTexto_(p.esposo, 80), esposa = limpiaTexto_(p.esposa, 80);
      const cE = normCel_(p.celEsposo), cA = normCel_(p.celEsposa);
      if (!esposo || !esposa || cE.length !== 10 || cA.length !== 10) return { ok: true, necesitaDatos: true };
      if (cE === cA) throw new Error('Los dos celulares no pueden ser el mismo.');
      if (buscarPorCel_(cE === cel ? cA : cE)) throw new Error('El otro celular ya está registrado con otra pareja.');
      pareja = crearPareja_({ esposo, esposa, cel: cE, cel2: cA, autoriza: 'Agregada por líder' });
    }
    if (pareja.id === g.lider) throw new Error('Esa pareja es la líder del grupo.');
    const insc = leer_(TABLAS.insc);
    if (insc.some(i => i.grupo === g.id && i.pareja === pareja.id && i.estado === 'activa')) {
      throw new Error('Esa pareja ya está en este grupo.');
    }
    retirarDeTemporada_(insc, pareja.id, g.temporada);
    agregar_(TABLAS.insc, { id: siguienteId_(TABLAS.insc, 'I-'), temporada: g.temporada, grupo: g.id,
      pareja: pareja.id, estado: 'activa', fecha: new Date(), agregadaPor: yo.id, salida: '' });
    return { ok: true, agregada: primer_(pareja.esposo) + ' y ' + primer_(pareja.esposa), estado: armarEstado_(yo) };
  },

  quitarPareja(p) {
    const yo = auth_(p);
    const g = grupoEditable_(yo, contexto_(yo), p.grupoId);
    leer_(TABLAS.insc).filter(i => i.grupo === g.id && i.pareja === p.parejaId && i.estado === 'activa')
      .forEach(i => { i.estado = 'retirada'; i.salida = new Date(); guardar_(TABLAS.insc, i); });
    return { ok: true, estado: armarEstado_(yo) };
  },

  /* ---------- admin ---------- */
  adminTemporada(p) {
    const yo = auth_(p);
    const ctx = contexto_(yo);
    if (!ctx.esAdmin) throw new Error('Solo para administradores.');
    const parejas = mapa_(leer_(TABLAS.parejas));
    const insc = leer_(TABLAS.insc);
    const grupos = leer_(TABLAS.grupos).filter(g => g.temporada === p.temporadaId)
      .map(g => grupoPublico_(g, parejas, insc, { miembros: true, revision: true }))
      .sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
    const t = ctx.temporadas.find(x => x.id === p.temporadaId);
    return { ok: true, temporadaId: p.temporadaId, grupos, fases: t ? fases_(t) : null };
  },

  guardarFechas(p) {
    const yo = auth_(p);
    const ctx = contexto_(yo);
    if (!ctx.esAdmin) throw new Error('Solo para administradores.');
    const t = ctx.temporadas.find(x => x.id === p.temporadaId);
    if (!t) throw new Error('No encontramos esa temporada en el calendario.');
    const f = { crearDesde: fechaISO_(p.crearDesde), inscDesde: fechaISO_(p.inscDesde), inscHasta: fechaISO_(p.inscHasta) };
    if (f.crearDesde && f.inscDesde && f.inscDesde < f.crearDesde) throw new Error('Las inscripciones no pueden abrir antes de que se puedan crear grupos.');
    if (f.inscDesde && f.inscHasta && f.inscHasta < f.inscDesde) throw new Error('La fecha límite debe ser después de la apertura de inscripciones.');
    const aFecha = iso => { if (!iso) return ''; const m = iso.split('-'); return new Date(+m[0], +m[1] - 1, +m[2]); };
    const fila = leer_(TABLAS.fechas).find(x => x.temporada === t.id) || { temporada: t.id };
    fila.nombre = t.nombre;
    fila.crearDesde = aFecha(f.crearDesde); fila.inscDesde = aFecha(f.inscDesde); fila.inscHasta = aFecha(f.inscHasta);
    if (fila._fila) guardar_(TABLAS.fechas, fila); else agregar_(TABLAS.fechas, fila);
    return { ok: true, fases: fases_(t), estado: armarEstado_(yo) };
  },
};

/* =================== ROLES =================== */
/** "Jr, Coord Kids" → { areas:['Jr'], coord:['Kids'], director:false } */
function rolesDe_(texto) {
  const r = { areas: [], coord: [], director: false };
  String(texto || '').split(/[,;\/|\n]+/).map(s => s.trim()).filter(Boolean).forEach(s => {
    const n = normTexto_(s);
    if (n.indexOf('director') === 0) r.director = true;
    else if (/^coord(inador(a|es)?)?\.?\s+/.test(n)) r.coord.push(s.replace(/^\s*coord[a-záéíóú]*\.?\s+/i, '').trim());
    else r.areas.push(s);
  });
  return r;
}
const mismaArea_ = (a, b) => normTexto_(a) === normTexto_(b) && normTexto_(a) !== '';

function contexto_(yo) {
  const temps = temporadas_();
  const lids = lideres_();
  const celulares = [yo.cel, yo.cel2].concat(String(yo.anteriores || '').split(',')).map(normCel_).filter(c => c.length === 10);
  const lid = celulares.map(c => lids.porCel[c]).filter(Boolean)[0];
  const roles = rolesDe_(lid && lid.rol);
  const admins = leer_(TABLAS.admins).map(a => normCel_(a.cel));
  const esAdmin = celulares.some(c => admins.indexOf(c) > -1);
  const activa = temporadaActiva_(temps);
  if (activa) activa.fases = fases_(activa);
  return {
    temporadas: temps, activa,
    rol: lid ? lid.rol : '', roles,
    area: roles.areas[0] || roles.coord[0] || '',
    esLider: !!lid,
    esCoord: roles.coord.length > 0 || roles.director || esAdmin,
    esDirector: roles.director,
    esAdmin,
    apruebaTodo: esAdmin || roles.director,
  };
}

function puedeAprobar_(ctx, g, yo) {
  if (ctx.apruebaTodo) return true;
  return g.lider !== yo.id && ctx.roles.coord.some(a => mismaArea_(a, g.area));
}

/** Quiénes aprueban un área: sus coordinadores (o los Directores si no hay). */
function coordinadoresDe_(area) {
  const l = lideres_().lista;
  let c = l.filter(x => rolesDe_(x.rol).coord.some(a => mismaArea_(a, area)));
  if (!c.length) c = l.filter(x => rolesDe_(x.rol).director);
  return c.map(x => ({ nombre: primer_(x.esposo) + ' y ' + primer_(x.esposa), cel: x.telEsposo || x.telEsposa, rol: x.rol }));
}

/* =================== ESTADO =================== */
function armarEstado_(yo) {
  const ctx = contexto_(yo);
  const parejas = mapa_(leer_(TABLAS.parejas));
  const grupos = leer_(TABLAS.grupos);
  const insc = leer_(TABLAS.insc);
  const tid = ctx.activa ? ctx.activa.id : null;
  const porTemp = {}; ctx.temporadas.forEach(t => porTemp[t.id] = t);

  const mias = insc.filter(i => i.pareja === yo.id && i.estado === 'activa');
  const miInscActual = tid ? mias.find(i => i.temporada === tid) : null;

  const lista = (tid ? grupos.filter(g => g.temporada === tid) : []).map(g => {
    const loLidero = g.lider === yo.id;
    const apruebo = puedeAprobar_(ctx, g, yo);
    const deMiArea = ctx.roles.coord.some(a => mismaArea_(a, g.area));
    if (g.aprobacion !== 'aprobado' && !loLidero && !apruebo && !ctx.esAdmin) return null;
    const esMio = miInscActual && miInscActual.grupo === g.id;
    const o = grupoPublico_(g, parejas, insc, {
      miembros: loLidero || ctx.esAdmin || deMiArea || ctx.esDirector,
      revision: loLidero || apruebo || ctx.esAdmin,
      soyMiembro: !!esMio, soyLider: loLidero,
    });
    o.puedoAprobar = apruebo && !loLidero && (g.aprobacion === 'pendiente' || !!g.cambios);
    o.deMiArea = deMiArea || ctx.apruebaTodo;
    if (loLidero && (g.aprobacion !== 'aprobado' || g.cambios)) o.coordinadores = coordinadoresDe_(g.area);
    return o;
  }).filter(Boolean).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));

  // Historial: temporadas que no son la actual
  const nombreTemp = (id, fallback) => (porTemp[id] && porTemp[id].nombre) || fallback || 'Temporada';
  const participe = mias.filter(i => i.temporada !== tid).map(i => {
    const g = grupos.find(x => x.id === i.grupo) || {};
    const l = parejas[g.lider] || {};
    const t = porTemp[i.temporada] || {};
    return { temporada: nombreTemp(i.temporada, g.temporadaNombre), inicio: t.inicio || i.temporada, fin: t.fin || '',
             grupo: g.nombre || '(grupo eliminado)', lider: l.esposo ? primer_(l.esposo) + ' y ' + primer_(l.esposa) : '',
             sesiones: parseSesiones_(g.sesiones).length };
  }).sort((a, b) => String(b.inicio).localeCompare(String(a.inicio)));
  const lidere = grupos.filter(g => g.lider === yo.id && g.temporada !== tid && g.aprobacion === 'aprobado').map(g => {
    const t = porTemp[g.temporada] || {};
    const miembros = insc.filter(i => i.grupo === g.id && i.estado === 'activa')
      .map(i => parejas[i.pareja]).filter(Boolean).map(x => x.esposo + ' y ' + x.esposa);
    return { temporada: nombreTemp(g.temporada, g.temporadaNombre), inicio: t.inicio || g.temporada, fin: t.fin || '',
             grupo: g.nombre, miembros, sesiones: parseSesiones_(g.sesiones).length };
  }).sort((a, b) => String(b.inicio).localeCompare(String(a.inicio)));

  const out = {
    yo: { id: yo.id, esposo: yo.esposo, esposa: yo.esposa, cel: yo.cel, cel2: yo.cel2,
          esLider: ctx.esLider, esCoord: ctx.esCoord, esAdmin: ctx.esAdmin, esDirector: ctx.esDirector,
          rol: ctx.rol, area: ctx.area, coordina: ctx.roles.coord },
    temporada: ctx.activa,
    grupos: lista,
    miGrupoId: miInscActual ? miInscActual.grupo : null,
    historial: { participe, lidere },
  };

  if (ctx.esAdmin) {
    const conGrupo = {};
    insc.filter(i => i.temporada === tid && i.estado === 'activa').forEach(i => conGrupo[i.pareja] = true);
    lista.filter(g => g.aprobacion === 'aprobado').forEach(g => { const l = grupos.find(x => x.id === g.id); if (l) conGrupo[l.lider] = true; });
    out.admin = {
      temporadas: ctx.temporadas.map(t => ({ id: t.id, nombre: t.nombre, inicio: t.inicio, fin: t.fin })),
      totalParejas: Object.keys(parejas).length,
      sinGrupo: Object.keys(parejas).map(k => parejas[k]).filter(x => !conGrupo[x.id])
        .map(x => ({ id: x.id, esposo: x.esposo, esposa: x.esposa, cel: x.cel, cel2: x.cel2 }))
        .sort((a, b) => a.esposo.localeCompare(b.esposo, 'es')),
    };
  }
  return out;
}

function grupoPublico_(g, parejas, insc, op) {
  const l = parejas[g.lider] || {};
  const activos = insc.filter(i => i.grupo === g.id && i.estado === 'activa');
  const cupo = Number(g.cupo) || 0;
  const o = {
    id: g.id, nombre: g.nombre, descripcion: g.descripcion, imagen: g.imagen, area: g.area,
    modalidad: g.modalidad, barrio: g.barrio, direccion: g.direccion, sesiones: parseSesiones_(g.sesiones),
    cupo, inscritos: activos.length,
    estado: g.estado === 'cerrado' ? 'cerrado' : (activos.length >= cupo ? 'lleno' : 'abierto'),
    abierto: g.estado !== 'cerrado', aprobacion: g.aprobacion || 'pendiente',
    lider: { esposo: l.esposo || '', esposa: l.esposa || '',
             cel: (op.miembros || op.soyMiembro || op.revision) ? (l.cel || '') : '',
             cel2: (op.miembros || op.soyMiembro || op.revision) ? (l.cel2 || '') : '' },
    soyMiembro: !!op.soyMiembro, soyLider: !!op.soyLider,
    creado: fechaISO_(g.creado),
  };
  if (op.revision) {
    o.nota = g.nota || '';
    if (g.cambios) { const c = JSON.parse(g.cambios); c.sesiones = parseSesiones_(c.sesiones); o.cambios = c; }
  }
  if (op.miembros) {
    o.miembros = activos.map(i => {
      const x = parejas[i.pareja] || {};
      return { id: i.pareja, esposo: x.esposo || '', esposa: x.esposa || '', cel: x.cel || '', cel2: x.cel2 || '',
               fecha: fechaISO_(i.fecha) };
    });
  }
  return o;
}

/* =================== SESIONES =================== */
/** "2026-12-13 14:00-15:00; 2026-12-20 14:00-15:00" ⇄ [{fecha, inicio, fin}] */
function parseSesiones_(txt) {
  if (Array.isArray(txt)) return txt;
  return String(txt || '').split(';').map(s => s.trim()).map(s => {
    const m = s.match(/^(\d{4}-\d{2}-\d{2})\s+(\d{2}:\d{2})-(\d{2}:\d{2})$/);
    return m ? { fecha: m[1], inicio: m[2], fin: m[3] } : null;
  }).filter(Boolean);
}
function textoSesiones_(lista) {
  return lista.slice().sort((a, b) => (a.fecha + a.inicio).localeCompare(b.fecha + b.inicio))
    .map(s => s.fecha + ' ' + s.inicio + '-' + s.fin).join('; ');
}

function validarGrupo_(g, temp) {
  g = g || {};
  const o = {
    nombre: limpiaTexto_(g.nombre, 60),
    descripcion: limpiaTexto_(g.descripcion, 800),
    modalidad: g.modalidad === 'Virtual' ? 'Virtual' : 'Presencial',
    barrio: limpiaTexto_(g.barrio, 60),
    direccion: limpiaTexto_(g.direccion, 200),
    cupo: Math.round(Number(g.cupo)),
  };
  if (!o.nombre) throw new Error('El grupo necesita un nombre.');
  if (o.modalidad === 'Presencial' && !o.direccion) throw new Error('Escriban la dirección donde se reúnen.');
  if (!(o.cupo >= 1 && o.cupo <= 200)) throw new Error('El cupo debe ser entre 1 y 200 parejas.');
  const ses = (Array.isArray(g.sesiones) ? g.sesiones : []).map(s => ({
    fecha: fechaISO_(s && s.fecha), inicio: String(s && s.inicio || ''), fin: String(s && s.fin || ''),
  }));
  if (!ses.length) throw new Error('Agreguen al menos una fecha de reunión.');
  if (ses.length > 60) throw new Error('Máximo 60 fechas por grupo.');
  const vistas = {};
  ses.forEach((s, i) => {
    const n = 'La fecha ' + (i + 1);
    if (!s.fecha) throw new Error(n + ' no es válida.');
    if (!/^\d{2}:\d{2}$/.test(s.inicio) || !/^\d{2}:\d{2}$/.test(s.fin)) throw new Error(n + ' necesita hora de inicio y de fin.');
    if (s.fin <= s.inicio) throw new Error(n + ': la hora de fin debe ser después de la de inicio.');
    if (temp && (s.fecha < temp.inicio || s.fecha > temp.fin)) {
      throw new Error(n + ' (' + fechaTexto_(s.fecha) + ') queda fuera de la temporada ' + temp.nombre + ' (' + fechaTexto_(temp.inicio) + ' a ' + fechaTexto_(temp.fin) + ').');
    }
    const k = s.fecha + s.inicio; if (vistas[k]) throw new Error('Hay dos fechas repetidas: ' + fechaTexto_(s.fecha) + ' a las ' + s.inicio + '.'); vistas[k] = 1;
  });
  o.sesiones = textoSesiones_(ses);
  return o;
}

/* =================== AYUDANTES =================== */
function auth_(p) {
  const yo = leer_(TABLAS.parejas).find(x => x.id === p.id);
  if (!yo || !p.token || yo.token !== p.token) throw new Error('SESION');
  return yo;
}

function conSesion_(pareja) {
  if (!pareja.token) { pareja.token = Utilities.getUuid(); guardar_(TABLAS.parejas, pareja); }
  return { ok: true, sesion: { id: pareja.id, token: pareja.token }, estado: armarEstado_(pareja) };
}

function crearPareja_(d) {
  const p = { id: siguienteId_(TABLAS.parejas, 'P-'), esposo: d.esposo, esposa: d.esposa,
              cel: d.cel || '', cel2: d.cel2 || '', registro: new Date(), autoriza: d.autoriza,
              token: Utilities.getUuid(), anteriores: '' };
  agregar_(TABLAS.parejas, p);
  return leer_(TABLAS.parejas).find(x => x.id === p.id);
}

function buscarPorCel_(cel) {
  if (!cel) return null;
  return leer_(TABLAS.parejas).find(x => x.cel === cel || x.cel2 === cel) || null;
}

function grupoEditable_(yo, ctx, grupoId) {
  const g = leer_(TABLAS.grupos).find(x => x.id === grupoId);
  if (!g) throw new Error('Ese grupo ya no existe.');
  if (g.lider !== yo.id && !ctx.esAdmin && !puedeAprobar_(ctx, g, yo)) throw new Error('Solo el líder del grupo puede hacer esto.');
  return g;
}

function retirarDeTemporada_(insc, parejaId, temporada) {
  insc.filter(i => i.pareja === parejaId && i.temporada === temporada && i.estado === 'activa')
    .forEach(i => { i.estado = 'retirada'; i.salida = new Date(); guardar_(TABLAS.insc, i); });
}

function guardarImagen_(img, nombre) {
  if (!img || !img.data) return '';
  const blob = Utilities.newBlob(Utilities.base64Decode(img.data), img.mimeType || 'image/jpeg',
    limpiaTexto_(nombre, 60).replace(/[\\/:*?"<>|]/g, '') + ' - ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm') + '.jpg');
  const f = carpeta_().createFile(blob);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return f.getId();
}

/* =================== FECHAS DE CADA TEMPORADA =================== */
function fases_(t) {
  const f = leer_(TABLAS.fechas).find(x => x.temporada === t.id) || {};
  const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const crearDesde = fechaISO_(f.crearDesde), inscDesde = fechaISO_(f.inscDesde), inscHasta = fechaISO_(f.inscHasta);
  const limite = inscHasta || t.fin;
  let insc = 'abiertas';
  if (inscDesde && hoy < inscDesde) insc = 'antes';
  else if (hoy > limite) insc = 'cerradas';
  return { crearDesde, inscDesde, inscHasta, limite, inscripciones: insc, puedeCrear: !crearDesde || hoy >= crearDesde };
}

function revisarInscripciones_(t) {
  const f = t.fases || fases_(t);
  if (f.inscripciones === 'antes') throw new Error('Las inscripciones abren el ' + fechaTexto_(f.inscDesde) + '.');
  if (f.inscripciones === 'cerradas') throw new Error('Las inscripciones y cambios cerraron el ' + fechaTexto_(f.limite) + '. Hablen con sus líderes.');
}

/* =================== LÍDERES (solo lectura) =================== */
function lideres_() {
  const h = SpreadsheetApp.openById(ID_LIDERES).getSheetByName(HOJA_LIDERES);
  const porCel = {}, lista = [];
  if (!h || h.getLastRow() < 2) return { porCel, lista };
  const ancho = h.getLastColumn();
  const enc = h.getRange(1, 1, 1, ancho).getDisplayValues()[0].map(normTexto_);
  const col = (...claves) => enc.findIndex(e => claves.every(k => e.indexOf(k) > -1));
  const cNombreO = col('nombre', 'esposo'), cNombreA = col('nombre', 'esposa');
  const cTelO = col('telefono', 'esposo'), cTelA = col('telefono', 'esposa');
  const cRol = enc.findIndex(e => e === 'rol');
  const filas = h.getRange(2, 1, h.getLastRow() - 1, ancho).getDisplayValues();
  filas.forEach(f => {
    const d = { esposo: String(f[cNombreO] || '').trim(), esposa: String(f[cNombreA] || '').trim(),
                telEsposo: normCel_(f[cTelO]), telEsposa: normCel_(f[cTelA]),
                rol: cRol > -1 ? String(f[cRol] || '').trim() : '' };
    if (!d.esposo && !d.esposa) return;
    lista.push(d);
    [d.telEsposo, d.telEsposa].forEach(t => { if (t.length === 10) porCel[t] = d; });
  });
  return { porCel, lista };
}

/* =================== TEMPORADAS (solo lectura, del calendario) =================== */
function temporadas_(sinCache) {
  const cache = CacheService.getScriptCache();
  if (!sinCache) { const c = cache.get('temporadas'); if (c) return JSON.parse(c); }
  const ss = SpreadsheetApp.openById(ID_CALENDARIO);
  const t = ss.getSheetByName(HOJA_TEMPORADAS);
  if (!t || t.getLastRow() < 2) return [];
  const tz = ss.getSpreadsheetTimeZone();
  const n = t.getLastRow() - 1;
  const val = t.getRange(2, 1, n, 5).getValues();
  const txt = t.getRange(2, 1, n, 5).getDisplayValues();
  const lista = val.map((r, i) => ({
    numero: txt[i][0].trim(), nombre: txt[i][1].trim(),
    inicio: fechaISO_(r[2], tz), fin: fechaISO_(r[3], tz), tema: txt[i][4].trim(),
  })).filter(x => x.inicio && x.fin && (x.nombre || x.numero))
    .map(x => Object.assign(x, { id: x.inicio, nombre: x.nombre || ('Temporada ' + x.numero) }))
    .sort((a, b) => a.inicio.localeCompare(b.inicio));
  cache.put('temporadas', JSON.stringify(lista), 300);
  return lista;
}

/** La temporada en curso; si estamos entre dos temporadas, la próxima. */
function temporadaActiva_(lista) {
  const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const enCurso = lista.find(t => t.inicio <= hoy && hoy <= t.fin);
  if (enCurso) return Object.assign({}, enCurso, { enCurso: true });
  const proxima = lista.find(t => t.inicio > hoy);
  return proxima ? Object.assign({}, proxima, { enCurso: false }) : null;
}

/* =================== TABLAS =================== */
function hoja_(def) {
  const ss = SpreadsheetApp.openById(ID_LIDERES);
  let h = ss.getSheetByName(def.nombre);
  if (!h) {
    h = ss.insertSheet(def.nombre);
    h.getRange(1, 1, 1, def.enc.length).setValues([def.enc]).setFontWeight('bold')
      .setFontColor('#D8B47C').setBackground('#000000').setVerticalAlignment('middle').setWrap(true);
    h.setFrozenRows(1);
    h.setRowHeight(1, 36);
    def.texto.forEach(k => {
      const c = def.claves.indexOf(k) + 1;
      h.getRange(2, c, h.getMaxRows() - 1, 1).setNumberFormat('@');
    });
    for (let i = 1; i <= def.enc.length; i++) h.setColumnWidth(i, 150);
  }
  return h;
}

function leer_(def) {
  const h = hoja_(def);
  const n = h.getLastRow() - 1;
  if (n < 1) return [];
  const val = h.getRange(2, 1, n, def.claves.length).getValues();
  return val.map((r, i) => {
    const o = { _fila: i + 2 };
    def.claves.forEach((k, j) => {
      let v = r[j];
      if (def.texto.indexOf(k) > -1) {
        // Si Sheets convirtió el texto en fecha, se devuelve a texto
        if (v instanceof Date) v = fechaISO_(v);
        v = k.indexOf('cel') === 0 ? normCel_(v) : String(v == null ? '' : v).trim();
      } else if (!(v instanceof Date) && typeof v !== 'number') v = String(v == null ? '' : v).trim();
      o[k] = v;
    });
    return o;
  }).filter(o => String(o[def.claves[0]] || '').trim());
}

function fila_(def, o) {
  return def.claves.map(k => {
    const v = o[k] == null ? '' : o[k];
    return def.texto.indexOf(k) > -1 && v !== '' ? String(v) : v;
  });
}

function agregar_(def, o) {
  const h = hoja_(def);
  const r = h.getLastRow() + 1;
  h.getRange(r, 1, 1, def.claves.length).setValues([fila_(def, o)]);
  o._fila = r;
}

function guardar_(def, o) {
  hoja_(def).getRange(o._fila, 1, 1, def.claves.length).setValues([fila_(def, o)]);
}

function siguienteId_(def, prefijo) {
  let max = 0;
  leer_(def).forEach(o => { const m = String(o.id).match(/(\d+)$/); if (m) max = Math.max(max, +m[1]); });
  return prefijo + ('000' + (max + 1)).slice(-4);
}

function mapa_(lista) { const m = {}; lista.forEach(x => m[x.id] = x); return m; }

/* =================== UTILIDADES =================== */
function normCel_(v) {
  const d = String(v == null ? '' : v).replace(/\D/g, '');
  return d.length > 10 ? d.slice(-10) : d;
}
function oculta_(cel) { const c = String(cel || ''); return c ? '••• ••• ' + c.slice(-4) : ''; }
function normTexto_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
}
function limpiaTexto_(s, max) { return String(s == null ? '' : s).replace(/[ \t]+/g, ' ').trim().slice(0, max); }
function primer_(n) { return String(n || '').trim().split(/\s+/)[0] || ''; }
function fechaTexto_(iso) {
  const M = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? (+m[3]) + ' de ' + M[+m[2] - 1] : String(iso || '');
}
function fechaISO_(f, tz) {
  if (f instanceof Date) return Utilities.formatDate(f, tz || TZ, 'yyyy-MM-dd');
  const m = String(f || '').trim().match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  const iso = String(f || '').match(/^\d{4}-\d{2}-\d{2}/);
  return iso ? iso[0] : '';
}
function carpeta_() {
  const it = DriveApp.getFoldersByName(CARPETA_IMAGENES);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_IMAGENES);
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
