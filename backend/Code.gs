/**
 * App del edificio · Backend de prueba (Google Apps Script)
 *
 * Qué hace:
 *   1. Busca en Gmail el correo mensual del admin con los Word de gastos comunes.
 *   2. Abre cada Word (.docx) y lee:
 *        - las tablas pegadas desde Excel como imagen (EMF), que guardan el texto adentro;
 *        - las tablas normales de Word (avisos de cobro por depto).
 *   3. Llena una planilla de Google con pestañas: Informes, Egresos, Cobros, Pagos, Gas, Fondos, Alertas.
 *   4. Guarda una copia de los Word originales en Drive (carpeta "Respaldos/AAAA-MM").
 *   5. Publica los datos como JSON para la web (doGet), con código por depto.
 *
 * Funciona igual en tu cuenta (reenviándote el correo) y en la cuenta del edificio
 * (donde el correo está en Enviados). La búsqueda de Gmail incluye Enviados.
 */

const CONFIG = {
  // Búsqueda en Gmail. Incluye Recibidos y Enviados.
  QUERY: 'has:attachment filename:docx (subject:"gastos comunes" OR "gastos comunes") newer_than:400d',
  // Nombre de la planilla que se crea la primera vez (su ID queda guardado).
  SHEET_NAME: 'App edificio · datos',
  // Carpeta raíz en Drive para guardar los originales.
  DRIVE_FOLDER: 'App edificio · Respaldos',
  // Deptos del edificio (sirve para reconocer filas).
  DEPTOS: ['1', '101', '102', '201', '202', '301', '302'],
};

/* =========================================================================
 * 1. ENTRADAS DE APPS SCRIPT
 * ========================================================================= */

/** Ejecutar a mano la primera vez, o dejarlo con un activador diario. */
function procesarCorreos() {
  const ss = getSpreadsheet_();
  const procesados = new Set(readColumn_(ss, 'Procesados', 0));
  const threads = GmailApp.search(CONFIG.QUERY, 0, 50);
  let nuevos = 0;

  // Se procesan del más antiguo al más nuevo: si el admin reenvía un mes corregido, la última versión es la que queda.
  const mensajes = [];
  threads.forEach(function (thread) { thread.getMessages().forEach(function (m) { mensajes.push(m); }); });
  mensajes.sort(function (a, b) { return a.getDate() - b.getDate(); });
  const fechaPorPeriodo = {};
  readTable_(ss, 'Informes').forEach(function (r) { fechaPorPeriodo[periodoTexto_(r.periodo)] = { fecha: fechaCorreo_(r.fechaCorreo), asunto: r.asunto }; });

  mensajes.forEach(function (msg) {
      const id = msg.getId();
      if (procesados.has(id)) return;
      const docs = msg.getAttachments().filter(function (a) {
        return /\.docx$/i.test(a.getName());
      });
      if (!docs.length) return;

      const archivos = docs.map(function (att) {
        const blob = att.copyBlob().setContentType('application/zip');
        const entries = Utilities.unzip(blob).map(function (b) {
          const name = b.getName();
          return {
            name: name,
            bytes: /\.emf$/i.test(name) ? b.getBytes() : null,
            text: /\.xml$/i.test(name) ? b.getDataAsString('UTF-8') : null,
          };
        });
        return { nombre: att.getName(), entries: entries, original: att.copyBlob() };
      });

      const informe = construirInforme(archivos);
      if (!informe.periodo) {
        appendRows_(ss, 'Procesados', [[id, msg.getDate(), msg.getSubject(), 'sin periodo reconocido']]);
        return;
      }
      informe.mensajeId = id;
      informe.fechaCorreo = msg.getDate();
      informe.asunto = msg.getSubject();

      const previo = fechaPorPeriodo[informe.periodo];
      if (previo && previo.fecha && previo.fecha > msg.getDate()) {
        // Ya hay una versión más nueva de este mes: esta queda registrada pero no se usa.
        appendRows_(ss, 'Procesados', [[id, msg.getDate(), msg.getSubject(), informe.periodo + ' (versión anterior, no usada)']]);
        return;
      }
      if (previo && previo.fecha && !mismoDia_(previo.fecha, msg.getDate())) {
        informe.alertas.push({ tipo: 'Informe reenviado', detalle: 'Llegó una nueva versión del informe de ' + informe.periodo + ' el ' + fechaCorta_(msg.getDate()) + '; reemplaza a la del ' + fechaCorta_(previo.fecha) + '. Los originales de ambas quedan en la carpeta del mes.' });
      }
      fechaPorPeriodo[informe.periodo] = { fecha: msg.getDate(), asunto: msg.getSubject() };
      informe.carpetaRespaldos = guardarOriginales_(informe.periodo, archivos, msg.getDate());
      escribirInforme_(ss, informe);
      appendRows_(ss, 'Procesados', [[id, msg.getDate(), msg.getSubject(), informe.periodo]]);
      nuevos++;
  });
  revisarContinuidad_(ss);
  const tr = leerTransferencias_(ss);
  Logger.log('Correos nuevos procesados: ' + nuevos + '. Transferencias nuevas: ' + tr + '. Planilla: ' + ss.getUrl());
}

/** API para la web: ?codigo=XXXX&periodo=2026-11 (periodo opcional: el último). */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.vista === 'app') {
    // La app completa, servida desde aquí mismo (archivo HTML "app" en este proyecto)
    return HtmlService.createHtmlOutputFromFile('app')
      .setTitle('Edificio Holanda 634')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (p.vista === 'subir') {
    return HtmlService.createHtmlOutput(PAGINA_SUBIDA)
      .setTitle('Subir respaldo · Edificio')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const ss = getSpreadsheet_();
  // 1) Código personal: entra con su nombre, depto y rol.
  const yo = persona_(ss, p.codigo);
  if (yo) return json_(todoPersona_(ss, yo));
  // 2) Código de depto: es una invitación para crear usuarios, no deja entrar.
  const inv = invitacion_(ss, p.codigo);
  if (inv) {
    return json_({ invitacion: true, depto: inv, personas: readTable_(ss, 'Personas').filter(function (r) {
      return String(r.depto) === inv && String(r.activo) !== 'no'; }).map(function (r) { return { nombre: String(r.nombre), tipo: String(r.tipo) }; }) });
  }
  return json_({ error: 'Código no válido' });
}

/** Todo lo que necesita la web en una sola llamada (?codigo=…&todo=1). */
function todo_(ss, depto, esCarga) {
  const t = function (n) { return readTable_(ss, n).map(function (r) { r.periodo = periodoTexto_(r.periodo); return r; }); };
  const informes = t('Informes');
  const resp = readTable_(ss, 'Respuestas');
  const alertas = t('Alertas').map(function (a) {
    let ult = null;
    resp.forEach(function (r) { if (periodoTexto_(r.periodo) === a.periodo && String(r.detalle) === String(a.detalle)) ult = r; });
    a.categoria = categoriaAlerta_(a.tipo);
    a.estado = ult ? String(ult.estado) : (a.categoria === 'tecnica' ? 'revision' : a.categoria === 'info' ? 'informativa' : 'abierta');
    a.nota = ult ? String(ult.nota || '') : '';
    a.respondidoPor = ult ? String(ult.quien) : '';
    a.fechaRespuesta = ult ? String(ult.fecha) : '';
    return a;
  }).filter(function (a) { return a.categoria !== 'ninguna' && (esCarga || (a.estado !== 'revision' && !(a.categoria === 'tecnica' && a.estado === 'cerrada'))); });
  const anuncios = readTable_(ss, 'Anuncios').map(function (a, i) { a.fila = i + 2; return a; }).filter(function (a) { return String(a.visible) !== 'no'; })
    .map(function (a) { return { fila: a.fila, fecha: String(a.fecha), quien: String(a.quien), texto: String(a.texto) }; })
    .reverse().slice(0, 20);
  asegurarConfig_(ss);
  const config = {};
  readTable_(ss, 'Config').forEach(function (r) { config[String(r.clave)] = String(r.valor); });
  return {
    depto: depto,
    config: config,
    residentes: readTable_(ss, 'Residentes').map(function (r) { return { depto: String(r.depto), nombre: String(r.nombre), tipo: String(r.tipo) }; }),
    documentos: documentos_(),
    // Transferencias: los vecinos ven depto, monto y fecha; el nombre del pagador solo lo ve el comité/admin.
    transferencias: readTable_(ss, 'Transferencias').filter(function (r) { return esCarga || (String(r.depto) && String(r.depto) !== 'ninguno'); }).map(function (r) {
      return { fecha: String(r.fecha).slice(0, 10), depto: String(r.depto), periodo: periodoTexto_(r.periodo), monto: Number(r.monto) || 0,
        banco: String(r.banco), ordenante: esCarga ? String(r.ordenante) : '', mensaje: esCarga ? String(r.mensaje) : '', como: String(r.como) };
    }),
    pagosAvisados: readTable_(ss, 'PagosAvisados').map(function (r) {
      const mio = String(r.depto) === depto; // el comprobante solo lo ve su depto (y el comité en la planilla)
      return { fecha: String(r.fecha), depto: String(r.depto), periodo: periodoTexto_(r.periodo), monto: Number(r.monto) || 0,
        fechaPago: String(r.fechaPago).slice(0, 10), link: mio ? String(r.link) : '', estado: String(r.estado || 'avisado'), nota: String(r.nota || '') };
    }),
    periodos: informes.map(function (r) { return r.periodo; }).sort().reverse(),
    informes: informes, egresos: t('Egresos'), cobros: t('Cobros'), pagos: t('Pagos'),
    gas: t('Gas'), fondos: t('Fondos'), alertas: alertas, anuncios: anuncios,
    obviados: readTable_(ss, 'Obviados').map(function (r) { return { clave: String(r.clave), proveedor: String(r.proveedor), alcance: String(r.alcance), motivo: String(r.motivo || ''), quien: String(r.quien) }; }),
    respaldosOtros: readTable_(ss, 'Registro').filter(function (r) { return !String(r.clave || '') && String(r.link || '').indexOf('http') === 0 && /^\d{4}-\d{2}/.test(periodoTexto_(r.periodo)); })
      .map(function (r) { return { periodo: periodoTexto_(r.periodo), descripcion: String(r.descripcion || ''), link: String(r.link), quien: String(r.quien || ''), fecha: String(r.fecha || '') }; }),
    respaldosFondo: readTable_(ss, 'Registro').reduce(function (o, r) { const k = String(r.clave || ''); if (k.indexOf('F|') === 0) (o[k] = o[k] || []).push(String(r.link)); return o; }, {}),
    arreglos: arreglos_(ss),
  };
}

/** Carpetas compartidas de documentos (Actas, Otros). Se crean solas y quedan visibles con el link. */
function documentos_() {
  const cache = CacheService.getScriptCache(), guardado = cache.get('documentos');
  if (guardado) return JSON.parse(guardado);
  const out = documentosDrive_();
  try { cache.put('documentos', JSON.stringify(out), 300); } catch (e) {}
  return out;
}
/** Lee las carpetas en Drive (lento; por eso se guarda 5 minutos en caché). */
function documentosDrive_() {
  const raiz = carpeta_(DriveApp.getRootFolder(), 'App edificio · Documentos');
  const out = {};
  [['actas', 'Actas'], ['otros', 'Otros']].forEach(function (par) {
    const f = carpeta_(raiz, par[1]);
    if (f.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const archivos = [];
    const it = f.getFiles();
    while (it.hasNext() && archivos.length < 50) {
      const a = it.next();
      archivos.push({ id: a.getId(), nombre: a.getName(), url: a.getUrl(), tipo: a.getMimeType(), fecha: Utilities.formatDate(a.getDateCreated(), 'America/Santiago', 'yyyy-MM-dd') });
    }
    archivos.sort(function (x, y) { return x.fecha < y.fecha ? 1 : -1; });
    out[par[0]] = { url: f.getUrl(), archivos: archivos };
  });
  return out;
}

/** Carpeta de documentos (Actas u Otros) a partir de la clave que manda la app. */
function carpetaDocs_(clave) {
  const nombre = { actas: 'Actas', otros: 'Otros' }[clave];
  return nombre ? carpeta_(carpeta_(DriveApp.getRootFolder(), 'App edificio · Documentos'), nombre) : null;
}
const DOC_MAX = 30 * 1024 * 1024;
const DOC_TIPOS = /^(application\/pdf|image\/.+|audio\/.+|video\/(mp4|quicktime)|text\/plain|application\/(msword|vnd\.openxmlformats-officedocument\..+|vnd\.ms-excel|vnd\.oasis\.opendocument\..+))$/;

/** Comité o admin suben un acta, audio u otro documento: queda en la carpeta de Drive y aparece en la app. */
function docSubir_(datos) {
  const ss = getSpreadsheet_();
  const quien = quienCarga_(ss, datos.codigo);
  if (!quien) return { error: 'Solo el comité o el admin pueden subir documentos' };
  const carpeta = carpetaDocs_(datos.carpeta);
  if (!carpeta) return { error: 'Carpeta no válida' };
  if (!DOC_TIPOS.test(datos.mimeType || '')) return { error: 'Ese tipo de archivo no se acepta (PDF, Word, Excel, fotos, audio o video)' };
  const bytes = Utilities.base64Decode(datos.base64 || '');
  if (!bytes.length || bytes.length > DOC_MAX) return { error: 'El archivo está vacío o pesa más de 30 MB' };
  const original = String(datos.archivo || '');
  const ext = (original.match(/\.[A-Za-z0-9]{2,5}$/) || [''])[0];
  let nombre = String(datos.nombre || '').replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || original.replace(/\.[A-Za-z0-9]{2,5}$/, '');
  if (ext && !nombre.toLowerCase().endsWith(ext.toLowerCase())) nombre += ext;
  const f = carpeta.createFile(Utilities.newBlob(bytes, datos.mimeType, nombre));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  appendRows_(ss, 'Registro', [[ahora_(), quien, '', '', '', 'Subió un documento a ' + datos.carpeta, nombre, f.getUrl()]]);
  CacheService.getScriptCache().remove('documentos');
  return { ok: true, url: f.getUrl() };
}

/** Comité o admin borran un documento: va a la papelera de Drive (se puede recuperar durante 30 días) y queda anotado en Registro. */
function docBorrar_(datos) {
  const ss = getSpreadsheet_();
  const quien = quienCarga_(ss, datos.codigo);
  if (!quien) return { error: 'Solo el comité o el admin pueden borrar documentos' };
  let f;
  try { f = DriveApp.getFileById(String(datos.id || '')); } catch (e) { return { error: 'No encontré el archivo' }; }
  const permitidas = ['actas', 'otros'].map(function (k) { return carpetaDocs_(k).getId(); });
  let ok = false;
  const ps = f.getParents();
  while (ps.hasNext()) if (permitidas.indexOf(ps.next().getId()) >= 0) ok = true;
  if (!ok) return { error: 'Ese archivo no es de Actas ni de Otros' };
  const nombre = f.getName();
  f.setTrashed(true);
  CacheService.getScriptCache().remove('documentos');
  appendRows_(ss, 'Registro', [[ahora_(), quien, '', '', '', 'Borró un documento (quedó en la papelera de Drive)', nombre, '']]);
  return { ok: true };
}

function asegurarConfig_(ss) {
  const sh = ss.getSheetByName('Config');
  const hay = readTable_(ss, 'Config').map(function (r) { return String(r.clave); });
  const faltan = CONFIG_CLAVES.filter(function (c) { return hay.indexOf(c[0]) < 0; }).map(function (c) { return [c[0], '', c[1]]; });
  if (faltan.length) sh.getRange(sh.getLastRow() + 1, 1, faltan.length, 3).setNumberFormat('@').setValues(faltan);
}

/** Un depto avisa que pagó, con comprobante opcional. Queda "avisado" hasta que el aviso del admin lo confirme. */
function avisarPago_(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const fila = persona_(ss, datos.codigo);
    if (!fila || !fila.depto) return { error: 'Código no válido' };
    const depto = String(fila.depto);
    const monto = Math.round(Number(datos.monto));
    if (!monto || monto < 0) return { error: 'Falta el monto' };
    if (!/^\d{4}-\d{2}$/.test(datos.periodo || '')) return { error: 'Mes no válido' };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(datos.fechaPago || '')) return { error: 'Falta la fecha del pago' };
    let link = '';
    if (datos.base64) {
      if (!/^(image\/(jpeg|png|webp|heic)|application\/pdf)$/.test(datos.mimeType || '')) return { error: 'Solo se aceptan fotos o PDF' };
      const bytes = Utilities.base64Decode(datos.base64);
      if (!bytes.length || bytes.length > MAX_BYTES) return { error: 'El archivo está vacío o pesa más de 10 MB' };
      const raiz = carpeta_(DriveApp.getRootFolder(), CONFIG.DRIVE_FOLDER);
      const carpeta = carpeta_(carpeta_(raiz, datos.periodo), 'Comprobantes de pago');
      const ext = datos.mimeType === 'application/pdf' ? 'pdf' : (datos.mimeType.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
      const nombre = datos.periodo + '_depto' + depto + '_' + Utilities.formatDate(new Date(), 'America/Santiago', 'yyyyMMdd-HHmmss') + '.' + ext;
      const archivo = carpeta.createFile(Utilities.newBlob(bytes, datos.mimeType, nombre));
      archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      link = archivo.getUrl();
    }
    appendRows_(ss, 'PagosAvisados', [[Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm'), depto, datos.periodo,
      monto, datos.fechaPago, link, 'avisado', (fila.nombre + ': ' + String(datos.nota || '')).slice(0, 300)]]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Cada depto edita sus residentes con su propio código. Reemplaza las filas de ese depto. */
function guardarResidentes_(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const fila = persona_(ss, datos.codigo);
    if (!fila || !fila.depto) return { error: 'Código no válido' };
    const depto = String(fila.depto);
    const tipos = ['propietario', 'arrendatario', 'residente'];
    const nuevas = (datos.residentes || []).slice(0, 10).map(function (r) {
      return [depto, String(r.nombre || '').trim().slice(0, 80), tipos.indexOf(r.tipo) >= 0 ? r.tipo : 'residente'];
    }).filter(function (r) { return r[1]; });
    const sh = ss.getSheetByName('Residentes');
    const n = sh.getLastRow();
    const otras = n < 2 ? [] : sh.getRange(2, 1, n - 1, 3).getValues().filter(function (r) { return String(r[0]) !== depto && String(r[0]); });
    if (n >= 2) sh.getRange(2, 1, n - 1, 3).clearContent();
    const todas = otras.map(function (r) { return [String(r[0]), String(r[1]), String(r[2])]; }).concat(nuevas);
    if (todas.length) sh.getRange(2, 1, todas.length, 3).setNumberFormat('@').setValues(todas);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Personas: un código por persona ---------- */

// Tipos de pregunta: 'admin' = le toca responder al admin (todos la ven); 'info' = informativa, sin acción;
// 'tecnica' = la revisa primero el comité (los vecinos no la ven hasta que el comité la pregunta); 'ninguna' = no es pregunta.
const CATEGORIAS = {
  admin: ['Fondo no cuadra', 'Total no cuadra', 'Egreso sin respaldo', 'Aviso incompleto', 'Falta informe', 'Boleta repetida', 'Boleta faltante', 'Cobro no cuadra'],
  info: ['Consumo atípico'],
  ninguna: ['Sin pago', 'oculto'],
};
function categoriaAlerta_(tipo) {
  const t = String(tipo);
  if (CATEGORIAS.admin.indexOf(t) >= 0) return 'admin';
  if (CATEGORIAS.info.indexOf(t) >= 0) return 'info';
  if (CATEGORIAS.ninguna.indexOf(t) >= 0) return 'ninguna';
  return 'tecnica';
}

const LETRAS_CODIGO = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // sin 0/O, 1/I/L

function persona_(ss, codigo) {
  const c = String(codigo || '').trim().toUpperCase();
  if (!c) return null;
  const r = readTable_(ss, 'Personas').find(function (x) { return String(x.codigo).trim().toUpperCase() === c && String(x.activo) !== 'no'; });
  return r ? { id: String(r.id), nombre: String(r.nombre), depto: String(r.depto), tipo: String(r.tipo), rol: String(r.rol || 'vecino').toLowerCase().replace('comité', 'comite') } : null;
}

function invitacion_(ss, codigo) {
  const c = String(codigo || '').trim().toUpperCase();
  if (!c) return null;
  const r = readTable_(ss, 'Codigos').find(function (x) { return String(x.codigo).trim().toUpperCase() === c; });
  return r ? String(r.depto) : null;
}

function codigoNuevo_(ss) {
  const usados = readTable_(ss, 'Personas').map(function (r) { return String(r.codigo).toUpperCase(); })
    .concat(readTable_(ss, 'Codigos').map(function (r) { return String(r.codigo).toUpperCase(); }));
  for (let k = 0; k < 50; k++) {
    let c = '';
    for (let i = 0; i < 6; i++) c += LETRAS_CODIGO.charAt(Math.floor(Math.random() * LETRAS_CODIGO.length));
    if (usados.indexOf(c) < 0) return c;
  }
  throw new Error('No pude generar un código');
}

/** Lo que cada uno ve de las personas (nunca los códigos). Todos ven nombre, depto, tipo y rol de todos (Deptos y vecinos).
 *  Teléfono y correo: según lo que eligió cada persona en "mostrar" ('todos' o 'comite'); su propio depto y el comité los ven siempre. */
function personasVisibles_(ss, yo, esCarga) {
  return readTable_(ss, 'Personas').filter(function (r) { return String(r.activo) !== 'no'; }).map(function (r) {
    const mismoDepto = String(r.depto) === yo.depto, mostrar = String(r.mostrar || '').toLowerCase() === 'todos' ? 'todos' : 'comite';
    const ve = esCarga || mismoDepto || String(r.id) === yo.id || mostrar === 'todos';
    const o = { id: String(r.id), nombre: String(r.nombre), depto: String(r.depto), tipo: String(r.tipo),
      rol: String(r.rol || 'vecino').toLowerCase().replace('comité', 'comite'), mostrar: mostrar,
      tieneContacto: !!(String(r.telefono || '').trim() || String(r.correo || '').trim()) };
    if (ve) { o.telefono = String(r.telefono || ''); o.correo = String(r.correo || ''); }
    if (esCarga || mismoDepto) { o.creado = String(r.creado); o.creadoPor = String(r.creadoPor); }
    return o;
  });
}

/** Limpia teléfono, correo y "quién lo ve" que manda la app. */
function contactoLimpio_(datos) {
  const tel = String(datos.telefono || '').replace(/[^0-9+ ]/g, '').replace(/\s+/g, ' ').trim().slice(0, 20);
  let correo = String(datos.correo || '').trim().slice(0, 80);
  if (correo && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(correo)) correo = '';
  return { telefono: tel, correo: correo, mostrar: datos.mostrar === 'todos' ? 'todos' : 'comite' };
}

/** Cada persona cambia su propio teléfono, correo y quién los ve. */
function guardarContacto_(datos) {
  const ss = getSpreadsheet_();
  const quien = persona_(ss, datos.codigo);
  if (!quien) return { error: 'Código no válido' };
  const c = contactoLimpio_(datos);
  const sh = ss.getSheetByName('Personas');
  const vals = sh.getDataRange().getValues(), head = vals[0];
  const iId = head.indexOf('id'), iT = head.indexOf('telefono'), iC = head.indexOf('correo'), iM = head.indexOf('mostrar');
  if (iT < 0 || iC < 0 || iM < 0) return { error: 'Falta actualizar la planilla: ejecuta una vez cualquier función o vuelve a implementar' };
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][iId]) !== quien.id) continue;
    sh.getRange(i + 1, iT + 1).setNumberFormat('@').setValue(c.telefono);
    sh.getRange(i + 1, iC + 1).setValue(c.correo);
    sh.getRange(i + 1, iM + 1).setValue(c.mostrar);
    return { ok: true };
  }
  return { error: 'No encontré tu usuario' };
}

/** Crea una persona en un depto. Sirve el código de invitación del depto o el código personal de alguien del mismo depto. */
function crearPersona_(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const quien = persona_(ss, datos.codigo);
    const depto = quien ? quien.depto : invitacion_(ss, datos.codigo);
    if (!depto) return { error: 'Código no válido' };
    const nombre = String(datos.nombre || '').trim().replace(/\s+/g, ' ');
    if (nombre.length < 2 || nombre.length > 60) return { error: 'Escribe un nombre' };
    const tipos = ['propietario', 'arrendatario', 'residente'];
    const tipo = tipos.indexOf(datos.tipo) >= 0 ? datos.tipo : 'residente';
    const codigo = codigoNuevo_(ss);
    const ahora = Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm');
    const cto = contactoLimpio_(datos);
    appendRows_(ss, 'Personas', [['P' + Date.now().toString(36), codigo, nombre, depto, tipo, 'vecino', ahora,
      quien ? quien.nombre : 'código del depto', 'si', cto.telefono ? "'" + cto.telefono : '', cto.correo, cto.mostrar]]);
    // también queda en Residentes (lo que se ve en Deptos y vecinos), si no estaba
    const yaEsta = readTable_(ss, 'Residentes').some(function (r) { return String(r.depto) === depto && norm_(r.nombre) === norm_(nombre); });
    if (!yaEsta) appendRows_(ss, 'Residentes', [[depto, nombre, tipo]]);
    return { ok: true, codigo: codigo, nombre: nombre, depto: depto };
  } finally {
    lock.releaseLock();
  }
}

/** Quita a una persona (queda en la planilla con activo = no). Puede hacerlo alguien de su depto o el comité. */
function quitarPersona_(datos) {
  const ss = getSpreadsheet_();
  const quien = persona_(ss, datos.codigo);
  if (!quien) return { error: 'Código no válido' };
  const sh = ss.getSheetByName('Personas');
  const vals = sh.getDataRange().getValues(), head = vals[0];
  const iId = head.indexOf('id'), iD = head.indexOf('depto'), iR = head.indexOf('rol'), iA = head.indexOf('activo'), iC = head.indexOf('creadoPor');
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][iId]) !== String(datos.id)) continue;
    const esComite = quien.rol === 'comite' || quien.rol === 'admin';
    const rolObj = String(vals[i][iR] || 'vecino').toLowerCase();
    if (!esComite && (String(vals[i][iD]) !== quien.depto || rolObj !== 'vecino')) return { error: 'No puedes quitar a esa persona' };
    if (rolObj !== 'vecino' && quien.rol !== 'admin' && !esComite) return { error: 'No puedes quitar a esa persona' };
    sh.getRange(i + 1, iA + 1).setValue('no');
    sh.getRange(i + 1, iC + 1).setValue(String(vals[i][iC]) + ' · quitado por ' + quien.nombre + ' el ' + Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd'));
    return { ok: true };
  }
  return { error: 'No encontré a esa persona' };
}

/** El comité cambia el código de invitación de un depto (por ejemplo, cuando alguien se muda). */
function cambiarInvitacion_(datos) {
  const ss = getSpreadsheet_();
  const quien = persona_(ss, datos.codigo);
  if (!quien || (quien.rol !== 'comite' && quien.rol !== 'admin')) return { error: 'Solo el comité puede cambiar códigos' };
  const depto = String(datos.depto);
  if (CONFIG.DEPTOS.indexOf(depto) < 0) return { error: 'Depto no válido' };
  const nuevo = codigoNuevo_(ss);
  const sh = ss.getSheetByName('Codigos');
  const vals = sh.getDataRange().getValues(), head = vals[0], iD = head.indexOf('depto'), iC = head.indexOf('codigo');
  let hecho = false;
  for (let i = 1; i < vals.length; i++) if (String(vals[i][iD]) === depto) { sh.getRange(i + 1, iC + 1).setNumberFormat('@').setValue(nuevo); hecho = true; }
  if (!hecho) appendRows_(ss, 'Codigos', [[depto, nuevo]]);
  appendRows_(ss, 'Registro', [[Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm'), quien.nombre, '', '', '', 'Cambió el código del depto ' + depto, '', '']]);
  return { ok: true, depto: depto, codigo: nuevo };
}

/** Para ejecutar a mano: completa id y código de las filas de Personas que escribiste a mano (admin, comité). */
function completarCodigos() {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName('Personas');
  const vals = sh.getDataRange().getValues(), head = vals[0];
  const iId = head.indexOf('id'), iC = head.indexOf('codigo'), iA = head.indexOf('activo'), iCr = head.indexOf('creado'), iR = head.indexOf('rol');
  for (let i = 1; i < vals.length; i++) {
    if (!String(vals[i][head.indexOf('nombre')]).trim()) continue;
    if (!vals[i][iId]) sh.getRange(i + 1, iId + 1).setValue('P' + Date.now().toString(36) + i);
    if (!vals[i][iC]) { const c = codigoNuevo_(ss); sh.getRange(i + 1, iC + 1).setNumberFormat('@').setValue(c); Logger.log(vals[i][head.indexOf('nombre')] + ': ' + c); }
    if (!vals[i][iA]) sh.getRange(i + 1, iA + 1).setValue('si');
    if (!vals[i][iR]) sh.getRange(i + 1, iR + 1).setValue('vecino');
    if (!vals[i][iCr]) sh.getRange(i + 1, iCr + 1).setValue(Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm'));
  }
}

/* ---------- Comprobantes de transferencia recibidos por correo ---------- */

const BANCOS_TRANSFERENCIA = 'from:(santander.cl OR bancoestado.cl OR bci.cl OR bancofalabella.com OR bancosecurity.cl OR bancochile.cl OR itau.cl OR scotiabank.cl OR bice.cl OR tenpo.cl OR mercadopago.cl OR machbank.cl) transferencia newer_than:90d';

/** Lee los correos de "transferencia recibida" y los anota en la hoja Transferencias. Devuelve cuántas nuevas. */
function leerTransferencias_(ss) {
  asegurarConfig_(ss);
  const cfg = {};
  readTable_(ss, 'Config').forEach(function (r) { cfg[String(r.clave)] = String(r.valor).trim().toLowerCase(); });
  const todas = cfg.transferenciasTodas === 'si';
  const ya = new Set(readColumn_(ss, 'Transferencias', 0));
  const pagadores = readTable_(ss, 'Pagadores');
  const filas = [];
  GmailApp.search(BANCOS_TRANSFERENCIA, 0, 100).forEach(function (th) {
    th.getMessages().forEach(function (msg) {
      const id = msg.getId();
      if (ya.has(id)) return;
      const t = leerComprobante(msg.getPlainBody() || msg.getBody(), msg.getFrom());
      if (!t) return; // no es una transferencia recibida (o no se entendió)
      const depto = deptoDePagador_(pagadores, t.ordenante) || deptoEnTexto_(t.mensaje);
      if (!todas && !depto && !/gasto|g\.?\s?c\b|comun|edificio|holanda/i.test(t.mensaje)) return;
      const fecha = t.fecha || Utilities.formatDate(msg.getDate(), 'America/Santiago', 'yyyy-MM-dd');
      filas.push([id, Utilities.formatDate(msg.getDate(), 'America/Santiago', 'yyyy-MM-dd HH:mm'), fecha, t.banco, t.ordenante, t.rut || '',
        t.monto, t.mensaje, depto || '', sumarMeses_(fecha.slice(0, 7), -1), depto ? (deptoDePagador_(pagadores, t.ordenante) ? 'pagador conocido' : 'depto en el mensaje') : 'por asignar']);
    });
  });
  if (filas.length) appendRows_(ss, 'Transferencias', filas);
  return filas.length;
}

const norm_ = function (s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(); };

function deptoDePagador_(pagadores, nombre) {
  const n = norm_(nombre);
  if (!n) return '';
  const r = pagadores.find(function (p) { const q = norm_(p.ordenante); return q && (n === q || n.indexOf(q) === 0 || q.indexOf(n) === 0); });
  return r ? String(r.depto) : '';
}

function deptoEnTexto_(txt) {
  const m = String(txt || '').match(/(?:depto|dpto|departamento|depa|dep)\.?\s*(?:n[°º]?\s*)?(\d{1,3})\b/i);
  return m && CONFIG.DEPTOS.indexOf(m[1]) >= 0 ? m[1] : '';
}

/**
 * Entiende los avisos de transferencia RECIBIDA de varios bancos chilenos (Santander, BancoEstado, BCI,
 * Falabella, Security y parecidos). Devuelve null si el correo no es una transferencia recibida.
 */
function leerComprobante(cuerpo, remitente) {
  const t = String(cuerpo || '').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&oacute;/g, 'ó').replace(/&aacute;/g, 'á')
    .replace(/&eacute;/g, 'é').replace(/&iacute;/g, 'í').replace(/&uacute;/g, 'ú').replace(/&ntilde;/g, 'ñ').replace(/&amp;/g, '&')
    .replace(/[|*#]/g, ' ').replace(/\s+/g, ' ').trim();
  // Las transferencias que uno HACE también llegan como "comprobante": se descartan.
  if (/te enviamos el detalle de la transferencia realizada|datos de origen tipo de cuenta/i.test(t)) return null;
  const pats = [
    /nuestro cliente (.+?) realiz[oó] una transferencia a tu cuenta/i,          // Santander a Santander
    /instruido por nuestro cliente (.+?),? le informamos/i,                      // Santander desde otro banco
    /cliente (.+?) ha instruido una transferencia/i,                             // Falabella
    /instruida por nuestro cliente (.+?) Datos de la Operaci/i,                  // BancoEstado
    /transferencia de fondos de (.+?) hacia tu cuenta/i,                         // BCI
    /cliente (.+?) le ha transferido/i,                                          // Security
    /(?:recibido|recibiste) una transferencia de (.+?)(?: por| desde|\.|,)/i,    // genérico
  ];
  let ordenante = '';
  for (let i = 0; i < pats.length && !ordenante; i++) { const m = t.match(pats[i]); if (m) ordenante = m[1].trim(); }
  if (!ordenante) return null;
  const mm = t.match(/Monto[^$]{0,40}\$\s?([\d.]+)/i) || t.match(/\$\s?([\d.]{4,})/);
  const monto = mm ? Number(mm[1].replace(/\./g, '')) : 0;
  if (!monto) return null;
  const f = t.match(/(\d{2})[\/-](\d{2})[\/-](\d{4})/);
  const fecha = f ? f[3] + '-' + f[2] + '-' + f[1] : '';
  const rut = (t.match(/Rut cuenta origen.*?(\d{1,2}\.\d{3}\.\d{3}-[\dkK])/i) || [])[1] || '';
  const msj = t.match(/(?:Comentario para el destinatario|Mensaje|Motivo:|Descripci[oó]n|Asunto|Comentario)\s*(.+?)\s*(?:Monto|N[uú]mero|Cuenta de destino|Para consultas|Fecha|Nota:|$)/i);
  let mensaje = msj ? msj[1].trim() : '';
  if (/^sin motivo|^transferencia realizada$/i.test(mensaje)) mensaje = '';
  const banco = (String(remitente || '').match(/@(?:[\w-]+\.)*?([\w-]+)\.(?:cl|com)/) || [])[1] || '';
  return { ordenante: ordenante, monto: monto, fecha: fecha, rut: rut, mensaje: mensaje.slice(0, 200), banco: banco };
}

/** Comité asigna un pagador a un depto: queda en Pagadores y se completan sus transferencias. */
function asignarPagador_(datos) {
  const ss = getSpreadsheet_();
  const quien = quienCarga_(ss, datos.codigo);
  if (!quien) return { error: 'Código de carga no válido' };
  if (CONFIG.DEPTOS.indexOf(String(datos.depto)) < 0 && datos.depto !== 'ninguno') return { error: 'Depto no válido' };
  const nombre = String(datos.ordenante || '').trim();
  if (!nombre) return { error: 'Falta el pagador' };
  appendRows_(ss, 'Pagadores', [[nombre, String(datos.depto), 'asignado por ' + quien + ' el ' + Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd')]]);
  const sh = ss.getSheetByName('Transferencias');
  const vals = sh.getDataRange().getValues();
  const head = vals[0], iO = head.indexOf('ordenante'), iD = head.indexOf('depto'), iC = head.indexOf('como');
  for (let i = 1; i < vals.length; i++) {
    if (norm_(vals[i][iO]) === norm_(nombre) && !String(vals[i][iD])) {
      sh.getRange(i + 1, iD + 1).setNumberFormat('@').setValue(String(datos.depto));
      sh.getRange(i + 1, iC + 1).setValue('asignado por ' + quien);
    }
  }
  return { ok: true };
}

/** Comité o admin publica un anuncio. */
function publicarAnuncio_(datos) {
  const ss = getSpreadsheet_();
  const quien = quienCarga_(ss, datos.codigo);
  if (!quien) return { error: 'Código de carga no válido' };
  const texto = String(datos.texto || '').trim();
  if (!texto || texto.length > 600) return { error: 'El anuncio está vacío o es muy largo' };
  let enviados = 0, aviso = '';
  if (datos.correo) {
    try { enviados = correoAnuncio_(ss, quien, texto); }
    catch (e) { aviso = 'Se publicó, pero no se pudo enviar el correo: ' + e.message; }
  }
  appendRows_(ss, 'Anuncios', [[Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm'), quien, texto, 'si', enviados || '']]);
  return { ok: true, enviados: enviados, aviso: aviso };
}

/** Comité o admin quitan un anuncio de la app (visible = no). Queda en la planilla y anotado en Registro. */
function quitarAnuncio_(datos) {
  const ss = getSpreadsheet_();
  const quien = quienCarga_(ss, datos.codigo);
  if (!quien) return { error: 'Solo el comité o el admin pueden quitar anuncios' };
  const sh = ss.getSheetByName('Anuncios'), fila = Number(datos.fila);
  if (!(fila >= 2 && fila <= sh.getLastRow())) return { error: 'No encontré ese anuncio; recarga la página' };
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], vals = sh.getRange(fila, 1, 1, head.length).getValues()[0];
  const iT = head.indexOf('texto'), iV = head.indexOf('visible');
  if (String(vals[iT]) !== String(datos.texto)) return { error: 'Los anuncios cambiaron; recarga la página' };
  sh.getRange(fila, iV + 1).setValue('no');
  appendRows_(ss, 'Registro', [[ahora_(), quien, '', '', '', 'Quitó un anuncio de la app', String(vals[iT]).split('\n')[0].slice(0, 100), '']]);
  return { ok: true };
}

/** Correos de las personas activas que dejaron uno. Se usan solo para avisar, en copia oculta (nadie ve los correos de los demás). */
function correosVecinos_(ss) {
  const vistos = {};
  return readTable_(ss, 'Personas').filter(function (r) { return String(r.activo) !== 'no'; })
    .map(function (r) { return String(r.correo || '').trim().toLowerCase(); })
    .filter(function (c) { if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(c) || vistos[c]) return false; vistos[c] = true; return true; });
}

/** Link a la app para el botón del correo: Config.urlApp si existe; si no, la app servida desde este mismo script. */
function urlApp_(ss) {
  const c = readTable_(ss, 'Config').find(function (r) { return String(r.clave) === 'urlApp'; });
  if (c && String(c.valor || '').indexOf('http') === 0) return String(c.valor);
  try { return ScriptApp.getService().getUrl() + '?vista=app'; } catch (e) { return ''; }
}

/** Manda el anuncio por correo a todos los registrados (desde la cuenta dueña del script: en producción, el correo de la comunidad). */
function correoAnuncio_(ss, quien, texto) {
  const para = correosVecinos_(ss);
  if (!para.length) return 0;
  if (MailApp.getRemainingDailyQuota() < para.length) throw new Error('se acabó el cupo diario de correos de Google; prueba mañana');
  const lineas = texto.split('\n'), titulo = lineas[0].trim().slice(0, 90), cuerpo = lineas.slice(1).join('\n').trim();
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    bcc: para.join(','),
    name: 'Comunidad Holanda 634',
    subject: 'Holanda 634 · ' + titulo,
    body: titulo + '\n\n' + cuerpo + '\n\n— ' + quien + '\n' + urlApp_(ss),
    htmlBody: htmlAnuncio_(titulo, cuerpo, quien, fechaLarga_(new Date()), urlApp_(ss)),
  });
  return para.length;
}

function fechaLarga_(d) {
  const m = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const t = new Date(Utilities.formatDate(d, 'America/Santiago', "yyyy-MM-dd'T'HH:mm:ss"));
  return t.getDate() + ' de ' + m[t.getMonth()] + ' de ' + t.getFullYear();
}

/** Diseño del correo: mismo estilo de la app (crema, verde, Inter). Hecho con tablas y estilos en línea para que se vea bien en Gmail y Outlook. */
function htmlAnuncio_(titulo, cuerpo, quien, fecha, url) {
  const e = function (t) { return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); };
  const parrafos = cuerpo ? e(cuerpo).split(/\n{2,}/).map(function (p) { return '<p style="margin:0 0 14px;font-size:16px;line-height:1.55;color:#2b2a26">' + p.replace(/\n/g, '<br>') + '</p>'; }).join('') : '';
  const f = "font-family:Inter,'Segoe UI',Helvetica,Arial,sans-serif;";
  return '<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>' +
    '<body style="margin:0;padding:0;background:#f3efe6;' + f + '">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f3efe6;padding:28px 12px"><tr><td align="center">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px">' +
      '<tr><td style="padding:0 6px 14px;' + f + 'font-size:14px;font-weight:700;color:#2f5d3a">&#9632; Holanda 634</td>' +
      '<td align="right" style="padding:0 6px 14px;' + f + 'font-size:12px;color:#8a8473">' + e(fecha) + '</td></tr>' +
      '<tr><td colspan="2" style="background:#2f5d3a;border-radius:18px 18px 0 0;padding:26px 28px 22px">' +
        '<div style="' + f + 'font-size:12px;letter-spacing:.06em;text-transform:uppercase;color:#cfe0c8;margin-bottom:8px">Anuncio de la comunidad</div>' +
        '<div style="' + f + 'font-size:24px;line-height:1.25;font-weight:700;color:#ffffff">' + e(titulo) + '</div></td></tr>' +
      '<tr><td colspan="2" style="background:#fbfaf6;border:1px solid #e7e1d4;border-top:0;border-radius:0 0 18px 18px;padding:24px 28px 26px">' +
        parrafos +
        '<p style="margin:6px 0 22px;' + f + 'font-size:14px;color:#6f6b5f">— ' + e(quien) + '</p>' +
        (url ? '<table role="presentation" cellpadding="0" cellspacing="0"><tr><td style="background:#2f5d3a;border-radius:99px"><a href="' + e(url) + '" style="display:inline-block;padding:12px 22px;' + f + 'font-size:15px;font-weight:600;color:#ffffff;text-decoration:none">Abrir la app del edificio</a></td></tr></table>' : '') +
      '</td></tr>' +
      '<tr><td colspan="2" style="padding:18px 8px 0;' + f + 'font-size:12px;line-height:1.5;color:#8a8473">Te llega porque tienes usuario en la app de la Comunidad Holanda 634 y dejaste este correo. Si no quieres recibir más avisos, bórralo en Mi depto › Quiénes entran › Tu contacto.</td></tr>' +
    '</table></td></tr></table></body></html>';
}

/** Comité o admin responde o cierra una pregunta (alerta). Queda todo en la hoja Respuestas; vale la última. */
function responderAlerta_(datos) {
  const ss = getSpreadsheet_();
  const quien = quienCarga_(ss, datos.codigo);
  if (!quien) return { error: 'Código de carga no válido' };
  if (['abierta', 'respondida', 'cerrada'].indexOf(datos.estado) < 0) return { error: 'Estado no válido' };
  const yo = persona_(ss, datos.codigo);
  if (yo && yo.rol === 'admin' && datos.estado !== 'respondida') return { error: 'El admin responde; cerrar o descartar le toca al comité' };
  if (!/^\d{4}-\d{2}$/.test(datos.periodo || '') || !datos.detalle) return { error: 'Falta la pregunta' };
  appendRows_(ss, 'Respuestas', [[Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm'), quien,
    datos.periodo, String(datos.detalle), datos.estado, String(datos.nota || '').trim().slice(0, 1000)]]);
  return { ok: true };
}

/* =========================================================================
 * 2. LECTURA DE ARCHIVOS (funciones puras: se prueban fuera de Google)
 * ========================================================================= */

/** Junta todos los Word de un correo en un solo informe mensual. */
function construirInforme(archivos) {
  const inf = {
    periodo: null, fechaEmision: null, totalGastos: null, totalResumenCobro: null, totalFondo: null, totalCobrado: null,
    egresos: [], cobros: [], pagos: [], gas: [], fondos: [], etiquetasFecha: [], costoM3: null,
    archivos: archivos.map(function (a) { return a.nombre; }),
  };

  archivos.forEach(function (arch) {
    arch.entries.forEach(function (en) {
      if (en.bytes && /\.emf$/i.test(en.name)) {
        const rows = emfRows(en.bytes);
        const plano = rows.map(function (r) { return r.map(function (c) { return c.t; }).join(' '); }).join('\n');
        detectarPeriodo_(inf, plano);
        if (/Detalle Gasto Com/i.test(plano)) parseDetalle_(inf, rows);
        else if (/Cobro Gasto Com/i.test(plano)) parseCobroResumen_(inf, rows);
        else if (/MEDIDORES|METROGAS|PRORRATEO/i.test(plano)) parseGas_(inf, rows);
      }
      if (en.text && /(^|\/)document\.xml$/.test(en.name) && /AVISO DE COBRO/i.test(en.text)) {
        parseAvisos_(inf, docxTables(en.text));
      }
    });
  });

  inf.alertas = calcularAlertas(inf);
  return inf;
}

/** Lee los textos de un EMF (registros EMR_EXTTEXTOUTW) y los agrupa en filas por altura. */
function emfRows(bytes) {
  const u8 = function (i) { return bytes[i] & 0xff; };
  const u32 = function (i) { return (u8(i) | (u8(i + 1) << 8) | (u8(i + 2) << 16) | (u8(i + 3) << 24)) >>> 0; };
  const i32 = function (i) { return u32(i) | 0; };
  const items = [];
  let i = 0;
  while (i + 8 <= bytes.length) {
    const type = u32(i), size = u32(i + 4);
    if (size < 8) break;
    if (type === 84) { // EMR_EXTTEXTOUTW
      const o = i + 36;
      const x = i32(o), y = i32(o + 4), n = u32(o + 8), off = u32(o + 12);
      let s = '';
      for (let k = 0; k < n; k++) s += String.fromCharCode(u8(i + off + 2 * k) | (u8(i + off + 2 * k + 1) << 8));
      s = s.replace(/\u0000/g, '').trim();
      if (s) items.push({ x: x, y: y, t: s });
    }
    if (type === 14) break; // EMR_EOF
    i += size;
  }
  items.sort(function (a, b) { return a.y - b.y || a.x - b.x; });
  const rows = [];
  items.forEach(function (it) {
    const last = rows[rows.length - 1];
    if (last && Math.abs(last.y - it.y) <= 2) last.cells.push(it);
    else rows.push({ y: it.y, cells: [it] });
  });
  return rows.map(function (r) { return r.cells.sort(function (a, b) { return a.x - b.x; }); });
}

/** Extrae tablas de word/document.xml como matrices de texto. */
function docxTables(xml) {
  const dec = function (s) {
    return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  };
  const textOf = function (frag) {
    const out = [];
    const re = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
    let m;
    while ((m = re.exec(frag))) out.push(dec(m[1]));
    return out.join('').replace(/\s+/g, ' ').trim();
  };
  const tables = [];
  const reT = /<w:tbl>([\s\S]*?)<\/w:tbl>/g;
  let t;
  while ((t = reT.exec(xml))) {
    const rows = [];
    const reR = /<w:tr[\s>][\s\S]*?<\/w:tr>/g;
    let r;
    while ((r = reR.exec(t[1]))) {
      const cells = [];
      const reC = /<w:tc>([\s\S]*?)<\/w:tc>/g;
      let c;
      while ((c = reC.exec(r[0]))) cells.push(textOf(c[1]));
      rows.push(cells);
    }
    tables.push(rows);
  }
  return tables;
}

/* ---------- utilidades de texto ---------- */

const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

/** "$ 51.321" → 51321 · "6,8600%" → 6.86 · "1,0823" → 1.0823 · "" → null */
function num(s) {
  if (s === null || s === undefined) return null;
  let v = String(s).replace(/\$/g, '').replace(/%/g, '').replace(/\s+/g, '').trim();
  if (!v) return null;
  if (/^-?\d{1,3}(\.\d{3})+$/.test(v)) v = v.replace(/\./g, '');
  else if (/^-?\d{1,3}(\.\d{3})+,\d+$/.test(v)) v = v.replace(/\./g, '').replace(',', '.');
  else v = v.replace(',', '.');
  return /^-?\d+(\.\d+)?$/.test(v) ? Number(v) : null;
}
function esNum_(s) { return num(s) !== null; }
function esDepto_(s) { return CONFIG.DEPTOS.indexOf(String(s).trim()) >= 0; }
function txt_(row) { return row.map(function (c) { return c.t; }); }
function soloPeso_(s) { return /^\$\s*$/.test(String(s).trim()); }

function fechaIso_(s) {
  const m = String(s || '').match(/(\d{1,2})\D+(\d{1,2})\D+(\d{4})/);
  if (!m) return null;
  return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
}

function detectarPeriodo_(inf, plano) {
  const re = new RegExp('(' + MESES.join('|') + ')\\s+(\\d{4})', 'ig');
  let m;
  while ((m = re.exec(plano))) {
    const p = m[2] + '-' + ('0' + (MESES.indexOf(m[1].toLowerCase()) + 1)).slice(-2);
    inf.etiquetasFecha.push({ texto: m[0], periodo: p });
  }
  if (!inf.periodo) {
    const inf2 = plano.match(new RegExp('Informe:\\s*(' + MESES.join('|') + ')\\s+(\\d{4})', 'i')) ||
      plano.match(new RegExp('^\\s*(' + MESES.join('|') + ')\\s+(\\d{4})\\s*$', 'im'));
    if (inf2) inf.periodo = inf2[2] + '-' + ('0' + (MESES.indexOf(inf2[1].toLowerCase()) + 1)).slice(-2);
  }
  const em = plano.match(/Fecha Emisi[oó]n:?\s*(\d{2}-\d{2}-\d{4})/i);
  if (em && !inf.fechaEmision) inf.fechaEmision = fechaIso_(em[1]);
}

/* ---------- Detalle de gasto común (egresos, fondos, totales) ---------- */

function parseDetalle_(inf, rows) {
  let categoria = null, zonaFondos = false, xReserva = null, xReparacion = null, esperaTotal = false;

  rows.forEach(function (row) {
    const t = txt_(row);
    const first = t[0];

    if (/^FONDO RESERVA/i.test(first)) { zonaFondos = true; xReserva = row[0].x; return; }
    if (/^FONDO REPARACIONES/i.test(first)) { zonaFondos = true; xReparacion = row[0].x; return; }
    if (/^TOTAL\s*$/i.test(first) && t.length === 1) { esperaTotal = true; return; }
    if (esperaTotal && t.length === 1 && esNum_(first)) { inf.totalCobrado = num(first); esperaTotal = false; return; }
    if (/^TOTAL/i.test(first) && t.length >= 2 && esNum_(t[t.length - 1])) {
      // El primer TOTAL es el gasto del mes; el segundo (tras sumar el fondo) es el total cobrado.
      if (inf.totalGastos === null) inf.totalGastos = num(t[t.length - 1]);
      else inf.totalCobrado = num(t[t.length - 1]);
      zonaFondos = false; return;
    }
    if (/^Fondo$/i.test(first) && esNum_(t[1])) { inf.totalFondo = num(t[1]); return; }
    if (/^Observaciones/i.test(first)) { zonaFondos = false; return; }

    if (zonaFondos) {
      // pares etiqueta → número; el fondo se decide por la posición horizontal
      let etiqueta = null, xEt = null;
      row.forEach(function (c) {
        if (soloPeso_(c.t)) return;
        if (esNum_(c.t) && etiqueta) {
          const fondo = (xReparacion !== null && Math.abs(xEt - xReparacion) < Math.abs(xEt - (xReserva || 0)))
            ? 'Fondo reparaciones' : 'Fondo reserva';
          inf.fondos.push({ fondo: fondo, concepto: etiqueta, monto: num(c.t) });
          etiqueta = null;
        } else if (!esNum_(c.t)) { etiqueta = c.t; xEt = c.x; }
      });
      return;
    }

    // Encabezado de categoría: "1.-", "2", "3", "4" + nombre + subtotal
    if (/^\d+(\.-)?$/.test(first) && t.length >= 2 && !esNum_(t[1])) {
      categoria = t[1];
      return;
    }
    // Ítem de egreso: "1.1", "2,3" ... con monto al final
    if (/^\d+[.,]\d+$/.test(first) && t.length >= 3 && esNum_(t[t.length - 1])) {
      const mids = t.slice(1, -1).filter(function (c) { return c.trim() && !soloPeso_(c); });
      const iEg = mids.findIndex(function (c) { return /^(E-?\s*\d+|PAC)$/i.test(c.trim()); });
      const proveedor = mids[0] || '';
      const egreso = iEg >= 0 ? mids[iEg].replace(/\s+/g, '') : '';
      const documento = iEg > 1 ? mids.slice(1, iEg).join(' ') : '';
      const descripcion = iEg >= 0 ? mids.slice(iEg + 1).join(' ') : mids.slice(1).join(' ');
      inf.egresos.push({
        item: first.replace(',', '.'),
        categoria: categoria || '',
        proveedor: proveedor,
        documento: documento,
        egreso: egreso,
        descripcion: descripcion.replace(/\s+/g, ' ').trim(),
        monto: num(t[t.length - 1]),
        soloInformativo: /solo\s+informaci/i.test(descripcion),
      });
    }
  });
}

/* ---------- Cobro por depto (resumen) ---------- */

function parseCobroResumen_(inf, rows) {
  // Cada fila: depto | % prorrateo | 9 o 10 montos (con o sin calefacción). El nombre viene en la fila siguiente.
  // Tolera variaciones de formato: "%" separado, depto pegado al %, depto en la fila de abajo.
  const leerFila = function (t) {
    if (t.length && !esDepto_(t[0])) {
      const partes = String(t[0]).split(/\s+/);
      if (esDepto_(partes[0])) t = partes.concat(t.slice(1));
    }
    if (!esDepto_(t[0])) return null;
    let resto = t.slice(1).filter(function (c) { return c.trim() && c.trim() !== '%' && !soloPeso_(c); });
    if (!resto.length) return { depto: t[0], pct: null, v: [] };
    let pct = null;
    const primero = num(resto[0]);
    if (primero !== null && primero <= 100 && (/%/.test(t.join(' ')) || /,/.test(resto[0]))) { pct = primero; resto = resto.slice(1); }
    return { depto: t[0], pct: pct, v: resto.filter(esNum_).map(num) };
  };

  // Encabezado: sirve para saber si hay columna de calefacción y cuotas extraordinarias (ej. "Renovacion Caldera cuota 3/3").
  const encabezado = rows.slice(0, 12).map(function (r) { return txt_(r).join(' '); }).join(' ');
  const hayCalef = /Calefacci/i.test(encabezado);
  const nombreExtra = /Renovaci/i.test(encabezado)
    ? ('Renovación caldera ' + ((encabezado.match(/cuota\s*\d+\s*\/\s*\d+/i) || [''])[0])).trim()
    : 'Cuota extraordinaria';

  for (let i = 0; i < rows.length; i++) {
    const t = txt_(rows[i]);
    if (/^TOTAL/i.test(t[0])) {
      const v = t.slice(1).map(num).filter(function (x) { return x !== null; });
      inf.totalResumenCobro = v[v.length - 1];
      continue;
    }
    let f = leerFila(t), nombreFila = i + 1;
    if (f && f.v.length < 8) {
      // depto y % en esta fila, montos en la de arriba o abajo
      const vecinas = [rows[i - 1], rows[i + 1]].filter(Boolean).map(txt_);
      const conMontos = vecinas.find(function (r) { const n = r.filter(esNum_).length; return n >= 9 && n <= 13 && !esDepto_(r[0]); });
      if (!conMontos) continue;
      f.v = conMontos.filter(esNum_).map(num);
      nombreFila = rows.indexOf(rows[i + 1]) === i + 1 && txt_(rows[i + 1]) === conMontos ? i + 2 : i + 1;
    }
    if (!f || f.v.length < 9 || f.v.length > 13) continue;
    if (inf.cobros.some(function (c) { return c.depto === f.depto; })) continue;
    let nombre = rows[nombreFila] ? txt_(rows[nombreFila]) : [];
    nombre = nombre.filter(function (c) { return !esNum_(c); }).join(' ');
    // Columnas fijas: 3 al inicio (GC neto, fondo reserva, total GC) y 5 al final
    // (fondo reparación, multa, gasto del mes, saldo anterior, total). Lo del medio: agua, calefacción, cuotas extra.
    const v = f.v, medio = v.slice(3, v.length - 5);
    const agua = medio[0] || 0;
    const calef = hayCalef && medio.length >= 2 ? medio[1] : 0;
    const extras = medio.slice(hayCalef && medio.length >= 2 ? 2 : 1);
    inf.cobros.push({
      depto: f.depto,
      propietario: nombre,
      prorrateoPct: f.pct,
      gcNeto: v[0],
      fondoReserva: v[1],
      totalGc: v[2],
      aguaCaliente: agua,
      calefaccion: calef,
      cuotaExtra: extras.reduce(function (s2, x) { return s2 + x; }, 0),
      cuotaExtraDetalle: extras.length ? nombreExtra : '',
      fondoReparacion: v[v.length - 5],
      multa: v[v.length - 4],
      gastoMes: v[v.length - 3],
      saldoAnterior: v[v.length - 2],
      total: v[v.length - 1],
    });
  }
}

/* ---------- Gas: medidores y prorrateo ---------- */

function parseGas_(inf, rows) {
  rows.forEach(function (row) {
    const t = txt_(row);
    if (/Costo m3/i.test(t[0])) { inf.costoM3 = num(t[t.length - 1]); return; }
    if (!esDepto_(t[0])) return;
    const tienePeso = t.some(function (c) { return c.indexOf('$') >= 0; });
    let g = inf.gas.find(function (x) { return x.depto === t[0]; });
    if (!g) { g = { depto: t[0] }; inf.gas.push(g); }
    if (!tienePeso && t.length === 4) {
      g.lecturaAnterior = num(t[1]); g.lecturaActual = num(t[2]); g.consumoM3 = num(t[3]);
    } else if (tienePeso && t.length >= 5) {
      g.calefaccion = num(t[1]); g.m3Prorrateo = num(t[2]); g.aguaCaliente = num(t[3]); g.totalGas = num(t[4]);
    }
  });
}

/* ---------- Avisos de cobro (tablas de Word): pagos por depto ---------- */

function parseAvisos_(inf, tables) {
  let actual = null;
  tables.forEach(function (tbl) {
    const plano = tbl.map(function (r) { return r.join(' | '); }).join('\n');
    if (/Nombre Copropietario/i.test(plano)) {
      actual = { depto: null, kv: {} };
      tbl.forEach(function (r) {
        const i = r.findIndex(function (c) { return /^Departamento:?$/i.test(c); });
        if (i >= 0 && r[i + 1]) actual.depto = r[i + 1].trim();
      });
      return;
    }
    if (!actual) return;
    tbl.forEach(function (r) {
      const ne = r.filter(function (c) { return c && c.trim(); });
      if (ne.length >= 2) actual.kv[ne[ne.length - 2].trim()] = ne[ne.length - 1].trim();
    });
    if (actual.depto) {
      const kv = actual.kv;
      inf.pagos.push({
        depto: actual.depto,
        boleta: (kv['Boleta N°'] || '').trim(),
        fecha: fechaIso_(kv['Fecha']),
        monto: num(kv['Monto del pago']),
        totalAPagarAviso: num(kv['TOTAL A PAGAR']),
      });
    }
    actual = null;
  });
}

/* =========================================================================
 * 3. ALERTAS (lo que un vecino que fiscaliza preguntaría)
 * ========================================================================= */

function calcularAlertas(inf) {
  const al = [];
  const add = function (tipo, detalle) {
    if (!al.some(function (a) { return a.detalle === detalle; })) al.push({ tipo: tipo, detalle: detalle });
  };
  const fmt = function (n) { return '$' + Math.round(n).toLocaleString('es-CL'); };
  const cerca = function (a, b, tol) { return Math.abs(a - b) <= (tol || 1); };

  // Boletas repetidas y saltos en la numeración
  const porBoleta = {};
  inf.pagos.filter(function (p) { return p.boleta; }).forEach(function (p) {
    (porBoleta[p.boleta] = porBoleta[p.boleta] || []).push(p.depto);
  });
  Object.keys(porBoleta).forEach(function (b) {
    if (porBoleta[b].length > 1) add('Boleta repetida', 'La boleta N° ' + b + ' aparece en los deptos ' + porBoleta[b].join(' y '));
  });
  const nums = Object.keys(porBoleta).map(Number).filter(function (n) { return !isNaN(n); }).sort(function (a, b) { return a - b; });
  for (let n = nums[0]; nums.length > 1 && n < nums[nums.length - 1]; n++) {
    if (nums.indexOf(n) < 0) add('Boleta faltante', 'Entre las boletas ' + nums[0] + ' y ' + nums[nums.length - 1] + ' no aparece la N° ' + n + ' (puede ser de otro pago; conviene preguntar)');
  }

  // Avisos incompletos: el admin no informó pagos o no mandó el aviso de todos los deptos
  if (inf.cobros.length && inf.pagos.length && inf.pagos.length < inf.cobros.length) {
    const faltan = inf.cobros.map(function (c) { return c.depto; }).filter(function (d) { return !inf.pagos.some(function (p) { return p.depto === d; }); });
    add('Aviso incompleto', 'El Word de avisos de cobro trae solo ' + inf.pagos.length + ' de ' + inf.cobros.length + ' deptos; faltan ' + faltan.join(', ') + ' (sus pagos no quedan informados)');
  }
  if (inf.pagos.length && inf.pagos.every(function (p) { return !p.monto && !p.boleta; })) {
    add('Aviso incompleto', 'Los avisos de este mes no informan ningún pago del período anterior');
  }

  // Deptos sin pago informado
  inf.cobros.forEach(function (c) {
    const p = inf.pagos.find(function (x) { return x.depto === c.depto; });
    if (p && !p.monto && c.saldoAnterior > 0) add('Sin pago', 'Depto ' + c.depto + ' no registra pago y arrastra saldo de ' + fmt(c.saldoAnterior));
  });

  // Sumas del detalle de egresos
  const sumaEgresos = inf.egresos.filter(function (e) { return !e.soloInformativo; }).reduce(function (s, e) { return s + e.monto; }, 0);
  if (inf.totalGastos !== null && !cerca(sumaEgresos, inf.totalGastos)) {
    add('Total no cuadra', 'Los egresos suman ' + fmt(sumaEgresos) + ' pero el detalle dice ' + fmt(inf.totalGastos));
  }
  if (inf.totalGastos !== null && inf.totalFondo !== null && inf.totalCobrado !== null &&
      !cerca(inf.totalGastos + inf.totalFondo, inf.totalCobrado)) {
    add('Total no cuadra', 'Gastos + fondo = ' + fmt(inf.totalGastos + inf.totalFondo) + ', pero el total cobrado dice ' + fmt(inf.totalCobrado));
  }

  // Cobro por depto: cada fila debe cuadrar
  let sumaProrrateo = 0, sumaGc = 0;
  inf.cobros.forEach(function (c) {
    sumaProrrateo += c.prorrateoPct || 0; sumaGc += c.gcNeto || 0;
    if (!cerca(c.gcNeto + c.fondoReserva, c.totalGc)) add('Cobro no cuadra', 'Depto ' + c.depto + ': GC neto + fondo de reserva ≠ total GC');
    if (!cerca(c.totalGc + c.aguaCaliente + c.calefaccion + (c.cuotaExtra || 0) + c.fondoReparacion + c.multa, c.gastoMes)) add('Cobro no cuadra', 'Depto ' + c.depto + ': la suma de ítems no da el gasto del mes');
    if (!cerca(c.gastoMes + c.saldoAnterior, c.total)) add('Cobro no cuadra', 'Depto ' + c.depto + ': gasto del mes + saldo anterior ≠ total');
    if (inf.totalGastos && !cerca(c.gcNeto, inf.totalGastos * c.prorrateoPct / 100, 2)) {
      add('Prorrateo no cuadra', 'Depto ' + c.depto + ': ' + c.prorrateoPct + '% de ' + fmt(inf.totalGastos) + ' da ' + fmt(inf.totalGastos * c.prorrateoPct / 100) + ', se cobró ' + fmt(c.gcNeto));
    }
    const aviso = inf.pagos.find(function (p) { return p.depto === c.depto; });
    if (aviso && aviso.totalAPagarAviso !== null && !cerca(aviso.totalAPagarAviso, c.total)) {
      add('Aviso distinto al resumen', 'Depto ' + c.depto + ': aviso dice ' + fmt(aviso.totalAPagarAviso) + ', resumen dice ' + fmt(c.total));
    }
  });
  const sumaTotales = inf.cobros.reduce(function (s, c) { return s + c.total; }, 0);
  if (!inf.cobros.length) add('Formato no reconocido', 'No se pudo leer el cobro por depto de este mes; revisar el Word "Cobro gastos comunes"');
  if (inf.cobros.length && inf.totalResumenCobro && !cerca(sumaTotales, inf.totalResumenCobro, 7)) add('Cobro no cuadra', 'Los totales por depto suman ' + fmt(sumaTotales) + ', la fila TOTAL dice ' + fmt(inf.totalResumenCobro));
  if (inf.cobros.length && !cerca(sumaProrrateo, 100, 0.01)) add('Prorrateo no cuadra', 'Los porcentajes suman ' + sumaProrrateo.toFixed(2) + '%');
  if (inf.cobros.length && inf.totalGastos !== null && !cerca(sumaGc, inf.totalGastos, 7)) add('Prorrateo no cuadra', 'El GC neto de los deptos suma ' + fmt(sumaGc) + ', el gasto total es ' + fmt(inf.totalGastos));

  // Gas: lecturas, cobro por m3 y total Metrogas
  const metrogas = inf.egresos.find(function (e) { return /metrogas/i.test(e.proveedor); });
  let sumaAgua = 0;
  inf.gas.forEach(function (g) {
    sumaAgua += (g.totalGas !== undefined ? g.totalGas : (g.aguaCaliente || 0));
    if (g.lecturaActual !== undefined && !cerca(g.lecturaActual - g.lecturaAnterior, g.consumoM3, 0.001)) add('Lectura no cuadra', 'Depto ' + g.depto + ': actual − anterior ≠ consumo');
    if (inf.costoM3 && g.consumoM3 !== undefined && g.aguaCaliente !== undefined && !cerca(g.consumoM3 * inf.costoM3, g.aguaCaliente, 2)) {
      add('Gas no cuadra', 'Depto ' + g.depto + ': ' + g.consumoM3 + ' m3 × ' + fmt(inf.costoM3) + ' = ' + fmt(g.consumoM3 * inf.costoM3) + ', se cobró ' + fmt(g.aguaCaliente));
    }
    const c = inf.cobros.find(function (x) { return x.depto === g.depto; });
    if (c && g.aguaCaliente !== undefined && !cerca(c.aguaCaliente, g.aguaCaliente)) add('Gas no cuadra', 'Depto ' + g.depto + ': informe de gas y cobro difieren');
  });
  // Consumo atípico: un depto con mucho menos o mucho más agua caliente que el resto (posible error de lectura)
  const consumos = inf.gas.filter(function (g) { return typeof g.consumoM3 === 'number'; }).map(function (g) { return g.consumoM3; }).sort(function (a, b) { return a - b; });
  if (consumos.length >= 5) {
    const med = consumos[Math.floor(consumos.length / 2)];
    inf.gas.forEach(function (g) {
      if (typeof g.consumoM3 !== 'number' || med <= 0) return;
      if (g.consumoM3 < med * 0.15) add('Consumo atípico', 'Depto ' + g.depto + ' consumió ' + g.consumoM3 + ' m3 de agua caliente; la mediana del edificio es ' + med + ' m3 (¿medidor o lectura?)');
      if (g.consumoM3 > med * 4) add('Consumo atípico', 'Depto ' + g.depto + ' consumió ' + g.consumoM3 + ' m3 de agua caliente; la mediana del edificio es ' + med + ' m3');
    });
  }
  if (metrogas && inf.gas.length && !cerca(sumaAgua, metrogas.monto, 7)) add('Gas no cuadra', 'Gas cobrado (agua caliente + calefacción) suma ' + fmt(sumaAgua) + ', boleta Metrogas ' + fmt(metrogas.monto));

  // Fondos: saldo anterior + ingresos − egresos = saldo actual
  ['Fondo reserva', 'Fondo reparaciones'].forEach(function (f) {
    const filas = inf.fondos.filter(function (x) { return x.fondo === f; });
    if (!filas.length) return;
    let saldoAnt = null, saldoAct = null, mov = 0;
    filas.forEach(function (x) {
      if (/saldo anterior/i.test(x.concepto)) saldoAnt = x.monto;
      else if (/saldo actual/i.test(x.concepto)) saldoAct = x.monto;
      else if (/ingreso/i.test(x.concepto)) mov += x.monto;
      else if (!/cta\.?\s*ahorro/i.test(x.concepto)) mov -= x.monto;
    });
    if (saldoAnt !== null && saldoAct !== null && !cerca(saldoAnt + mov, saldoAct)) add('Fondo no cuadra', f + ': ' + fmt(saldoAnt) + ' + movimientos ' + fmt(mov) + ' ≠ saldo actual ' + fmt(saldoAct));
    const ahorro = filas.find(function (x) { return /cta\.?\s*ahorro/i.test(x.concepto); });
    if (ahorro && saldoAct && ahorro.monto !== saldoAct) add('Fondo no cuadra', f + ': saldo actual ' + fmt(saldoAct) + ' pero la cuenta de ahorro informa ' + fmt(ahorro.monto));
  });

  // Etiquetas de fecha que no corresponden al periodo
  if (inf.periodo) {
    const vistos = {};
    inf.etiquetasFecha.forEach(function (e) {
      const dif = Math.abs(mesesEntre_(e.periodo, inf.periodo));
      if (dif > 2 && !vistos[e.texto.toLowerCase()]) { vistos[e.texto.toLowerCase()] = 1; add('Fecha rara', 'Aparece "' + e.texto + '" en el informe de ' + inf.periodo); }
    });
  }

  // Egresos sin N° de egreso o documento
  inf.egresos.forEach(function (e) {
    if (!e.egreso && !e.documento) add('Egreso sin respaldo', e.item + ' ' + e.proveedor + ' (' + fmt(e.monto) + ') no indica documento ni N° de egreso');
  });
  return al;
}

/**
 * Revisa la continuidad entre meses (con todos los meses ya cargados):
 *  - meses que faltan entre el primero y el último;
 *  - el saldo anterior de cada fondo debe ser igual al saldo actual del mes previo.
 * Recibe filas {periodo, fondo, concepto, monto}; devuelve alertas {periodo, tipo, detalle}.
 */
function calcularContinuidad(fondos) {
  const fmt = function (n) { return '$' + Math.round(n).toLocaleString('es-CL'); };
  const periodos = Array.from(new Set(fondos.map(function (f) { return f.periodo; }))).sort();
  const al = [];
  const saldo = function (p, fondo, re) {
    const r = fondos.find(function (f) { return f.periodo === p && f.fondo === fondo && re.test(f.concepto); });
    return r ? Number(r.monto) : null;
  };
  for (let i = 1; i < periodos.length; i++) {
    const prev = periodos[i - 1], cur = periodos[i], salto = mesesEntre_(cur, prev);
    if (salto > 1) {
      const faltan = [];
      for (let k = 1; k < salto; k++) faltan.push(sumarMeses_(prev, k));
      al.push({ periodo: cur, tipo: 'Falta informe', detalle: 'No hay informe de ' + faltan.join(', ') + '; los movimientos de esos meses no se pueden revisar' });
    }
    ['Fondo reserva', 'Fondo reparaciones'].forEach(function (fondo) {
      const act = saldo(prev, fondo, /saldo actual/i), ant = saldo(cur, fondo, /saldo anterior/i);
      if (act === null || ant === null) return;
      if (salto === 1) {
        if (Math.abs(act - ant) <= 1) return;
        al.push({ periodo: cur, tipo: 'Fondo no cuadra', detalle: fondo + ': cerró ' + prev + ' con ' + fmt(act) + ' pero ' + cur + ' parte con ' + fmt(ant) + ' (' + (ant > act ? 'aparecen ' : 'desaparecen ') + fmt(Math.abs(ant - act)) + ' sin explicación en los informes)' });
      } else {
        // En los meses sin informe se espera el ingreso mensual normal del fondo; lo que falte se gastó.
        const ingresoMes = saldo(cur, fondo, /ingreso/i) || 0;
        const esperado = act + ingresoMes * (salto - 1);
        if (Math.abs(esperado - ant) <= 1) return;
        al.push({ periodo: cur, tipo: 'Fondo no cuadra', detalle: fondo + ': entre ' + prev + ' y ' + cur + ' ' + (ant < esperado ? 'salieron ' : 'entraron ') + fmt(Math.abs(esperado - ant)) + ' en meses sin informe (cerró en ' + fmt(act) + ', con el ingreso normal debía partir en ' + fmt(esperado) + ' y parte en ' + fmt(ant) + ')' });
      }
    });
  }
  return al;
}

function sumarMeses_(p, n) {
  const a = p.split('-').map(Number);
  const t = a[0] * 12 + (a[1] - 1) + n;
  return Math.floor(t / 12) + '-' + ('0' + (t % 12 + 1)).slice(-2);
}

function revisarContinuidad_(ss) {
  const fondos = readTable_(ss, 'Fondos').map(function (r) { r.periodo = periodoTexto_(r.periodo); return r; });
  const sh = ss.getSheetByName('Alertas');
  const filas = readTable_(ss, 'Alertas').map(function (r) { r.periodo = periodoTexto_(r.periodo); return r; })
    .filter(function (r) { return !/cerró|Falta informe/.test(r.detalle + r.tipo); });
  const nuevas = filas.concat(calcularContinuidad(fondos))
    .sort(function (a, b) { return a.periodo < b.periodo ? 1 : a.periodo > b.periodo ? -1 : 0; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  appendRows_(ss, 'Alertas', nuevas.map(function (a) { return [a.periodo, a.tipo, a.detalle]; }));
}

function mesesEntre_(a, b) {
  const pa = a.split('-').map(Number), pb = b.split('-').map(Number);
  return (pa[0] - pb[0]) * 12 + (pa[1] - pb[1]);
}

/* =========================================================================
 * 3b. SUBIDA DE RESPALDOS (boletas, facturas, cotizaciones, fotos)
 * Solo con código de carga (pestaña CodigosCarga). Nunca borra ni reemplaza: solo agrega.
 * ========================================================================= */

const MAX_BYTES = 10 * 1024 * 1024; // 10 MB por archivo

function claveEgreso_(periodo, e) {
  return [periodo, e.item, String(e.proveedor || '').trim(), Number(e.monto) || 0].join('|');
}

/** Clave de un gasto pagado con fondos (hoja Fondos): F|periodo|fondo|concepto|monto. */
function claveFondo_(periodo, f) {
  return ['F', periodo, String(f.fondo || '').trim(), String(f.concepto || '').trim(), Number(f.monto) || 0].join('|');
}

/** Marca un gasto como "no requiere documento" (o lo revierte). Solo comité o admin.
 *  alcance 'mes' = solo ese gasto; 'siempre' = todos los gastos de ese proveedor. */
function obviar_(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const quien = quienCarga_(ss, datos.codigo);
    if (!quien) return { error: 'Solo el comité o el admin pueden hacer eso' };
    const clave = String(datos.clave || ''), prov = String(datos.proveedor || '').trim();
    if (!clave) return { error: 'Falta el gasto' };
    const sh = ss.getSheetByName('Obviados');
    if (datos.quitar) {
      const vals = sh.getDataRange().getValues();
      const norm = function (t) { return String(t || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/^(sr|sra|srta)\.?\s+/, '').replace(/[^a-z0-9]+/g, ' ').trim(); };
      for (let i = vals.length - 1; i >= 1; i--) {
        if (String(vals[i][3]) === clave || (String(vals[i][5]) === 'siempre' && norm(vals[i][4]) === norm(prov))) sh.deleteRow(i + 1);
      }
      return { ok: true };
    }
    const periodo = clave.split('|')[clave.indexOf('F|') === 0 ? 1 : 0];
    appendRows_(ss, 'Obviados', [[ahora_(), quien, periodo, clave, prov, datos.alcance === 'siempre' ? 'siempre' : 'mes', String(datos.motivo || '').slice(0, 200)]]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function quienCarga_(ss, codigo) {
  const c = String(codigo || '').trim().toUpperCase();
  if (!c) return null;
  const p = persona_(ss, c);
  if (p) return (p.rol === 'comite' || p.rol === 'admin') ? p.nombre + (p.rol === 'admin' ? ' (admin)' : ' (comité)') : null;
  const r = readTable_(ss, 'CodigosCarga').find(function (x) { return String(x.codigo).trim().toUpperCase() === c; });
  return r ? r.quien : null;
}

/** Para la página de subida: valida el código y devuelve meses y egresos. */
function listarParaCarga(codigo) {
  const ss = getSpreadsheet_();
  const quien = quienCarga_(ss, codigo);
  if (!quien) return { error: 'Código de carga no válido' };
  const egresos = readTable_(ss, 'Egresos').map(function (r) {
    r.periodo = periodoTexto_(r.periodo);
    return {
      periodo: r.periodo,
      clave: claveEgreso_(r.periodo, r),
      texto: r.item + ' · ' + r.proveedor + ' · ' + r.descripcion + ' · $' + Number(r.monto).toLocaleString('es-CL') +
        (r.respaldo ? '  ✓' : ''),
      egreso: r.egreso,
      tieneRespaldo: !!r.respaldo,
    };
  });
  const periodos = Array.from(new Set(egresos.map(function (e) { return e.periodo; }))).sort().reverse();
  return { quien: quien, periodos: periodos, egresos: egresos };
}

/**
 * Guarda un archivo en Drive y lo amarra al egreso.
 * datos = { codigo, periodo, clave (o vacío para "otro"), descripcion, nombre, mimeType, base64 }
 */
function subirRespaldo(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const quien = quienCarga_(ss, datos.codigo);
    if (!quien) return { error: 'Código de carga no válido' };
    if (!/^\d{4}-\d{2}$/.test(datos.periodo || '')) return { error: 'Mes no válido' };
    if (!/^(image\/(jpeg|png|webp|heic)|application\/pdf)$/.test(datos.mimeType || '')) return { error: 'Solo se aceptan fotos o PDF' };
    const bytes = Utilities.base64Decode(datos.base64 || '');
    if (!bytes.length || bytes.length > MAX_BYTES) return { error: 'El archivo está vacío o pesa más de 10 MB' };

    // Datos del egreso (si se eligió uno)
    let egreso = null;
    if (datos.clave) {
      egreso = readTable_(ss, 'Egresos').map(function (r) { r.periodo = periodoTexto_(r.periodo); return r; })
        .find(function (r) { return claveEgreso_(r.periodo, r) === datos.clave; });
      if (!egreso) {
        // ¿Es un gasto pagado con fondos?
        const fr = readTable_(ss, 'Fondos').map(function (r) { r.periodo = periodoTexto_(r.periodo); return r; })
          .find(function (r) { return claveFondo_(r.periodo, r) === datos.clave; });
        if (!fr) return { error: 'No encontré ese gasto; recarga la página' };
        egreso = { egreso: '', item: 'fondo', proveedor: fr.fondo, descripcion: fr.concepto + ' (' + fr.fondo + ')', esFondo: true };
      }
    }

    // Carpeta: Respaldos / AAAA-MM / Boletas
    const raiz = carpeta_(DriveApp.getRootFolder(), CONFIG.DRIVE_FOLDER);
    const carpeta = carpeta_(carpeta_(raiz, datos.periodo), 'Boletas');
    const ext = datos.mimeType === 'application/pdf' ? 'pdf' : (datos.mimeType.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
    const etiqueta = egreso ? (egreso.egreso || egreso.item) + '_' + egreso.proveedor : 'otro_' + (datos.descripcion || 'respaldo');
    const nombre = (datos.periodo + '_' + etiqueta + '_' + Utilities.formatDate(new Date(), 'America/Santiago', 'yyyyMMdd-HHmmss'))
      .replace(/[^\w\-áéíóúñÁÉÍÓÚÑ]+/g, '_').slice(0, 120) + '.' + ext;
    const archivo = carpeta.createFile(Utilities.newBlob(bytes, datos.mimeType, nombre));
    archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    archivo.setDescription('Subido por ' + quien + (egreso ? ' · ' + egreso.descripcion : ' · ' + (datos.descripcion || '')));
    const link = archivo.getUrl();

    // Bitácora (fuente de verdad de los respaldos)
    appendRows_(ss, 'Registro', [[
      Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm'),
      quien, datos.periodo, datos.clave || '', egreso ? egreso.egreso : '',
      egreso ? egreso.descripcion : String(datos.descripcion || '').slice(0, 200), nombre, link,
    ]]);

    // Link en la fila del egreso (los de fondos viven solo en Registro)
    if (egreso && !egreso.esFondo) {
      const sh = ss.getSheetByName('Egresos');
      const vals = sh.getDataRange().getValues();
      const head = vals[0];
      const iResp = head.indexOf('respaldo');
      for (let i = 1; i < vals.length; i++) {
        const r = {};
        head.forEach(function (h, k) { r[h] = vals[i][k]; });
        if (claveEgreso_(periodoTexto_(r.periodo), r) === datos.clave) {
          const actual = String(vals[i][iResp] || '');
          sh.getRange(i + 1, iResp + 1).setValue(actual ? actual + '\n' + link : link);
          break;
        }
      }
    }
    return { ok: true, link: link, nombre: nombre };
  } finally {
    lock.releaseLock();
  }
}

// ───────────────────────── Arreglos (v15) ─────────────────────────
// Un arreglo es una ficha con etapas: reportado → cotizando → aprobado → hecho → pagado (o descartado).
// La hoja Arreglos guarda el estado actual; ArreglosEventos es la bitácora (fotos, cotizaciones, notas, decisiones).
const FONDOS_ARREGLO = ['reserva', 'reparaciones', 'gasto comun', 'cuota extra'];
const ETAPAS_ARREGLO = ['reportado', 'cotizando', 'aprobado', 'hecho', 'pagado', 'descartado'];

function arreglos_(ss) {
  const ev = readTable_(ss, 'ArreglosEventos').map(function (r) {
    return { idArreglo: String(r.idArreglo), fecha: String(r.fecha), quien: String(r.quien), rol: String(r.rol), tipo: String(r.tipo),
      texto: String(r.texto || ''), monto: Number(r.monto) || 0, proveedor: String(r.proveedor || ''), link: String(r.link || '') };
  });
  return readTable_(ss, 'Arreglos').filter(function (r) { return String(r.id); }).map(function (r) {
    const id = String(r.id);
    return { id: id, creado: String(r.creado), titulo: String(r.titulo), detalle: String(r.detalle || ''), depto: String(r.depto || ''),
      reportadoPor: String(r.reportadoPor || ''), estado: String(r.estado || 'reportado'), fondo: String(r.fondo || ''),
      monto: Number(r.monto) || 0, proveedor: String(r.proveedor || ''), pagoPeriodo: periodoTexto_(r.pagoPeriodo || ''),
      pagoRef: String(r.pagoRef || ''), actualizado: String(r.actualizado || r.creado),
      eventos: ev.filter(function (e) { return e.idArreglo === id; }) };
  }).reverse();
}

function ahora_() { return Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm'); }

/** Guarda un archivo (foto o PDF) en Respaldos / Arreglos / <id>. Devuelve el link o un error. */
function archivoArreglo_(id, etiqueta, datos) {
  if (!datos.base64) return { link: '' };
  if (!/^(image\/(jpeg|png|webp|heic)|application\/pdf)$/.test(datos.mimeType || '')) return { error: 'Solo se aceptan fotos o PDF' };
  const bytes = Utilities.base64Decode(datos.base64);
  if (!bytes.length || bytes.length > MAX_BYTES) return { error: 'El archivo está vacío o pesa más de 10 MB' };
  const raiz = carpeta_(DriveApp.getRootFolder(), CONFIG.DRIVE_FOLDER);
  const carpeta = carpeta_(carpeta_(raiz, 'Arreglos'), id);
  const ext = datos.mimeType === 'application/pdf' ? 'pdf' : (datos.mimeType.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
  const nombre = (id + '_' + etiqueta + '_' + Utilities.formatDate(new Date(), 'America/Santiago', 'yyyyMMdd-HHmmss'))
    .replace(/[^\w\-áéíóúñÁÉÍÓÚÑ]+/g, '_').slice(0, 120) + '.' + ext;
  const f = carpeta.createFile(Utilities.newBlob(bytes, datos.mimeType, nombre));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { link: f.getUrl() };
}

/** Cualquier persona con usuario reporta un problema. datos = { codigo, titulo, detalle, base64?, mimeType? } */
function arregloNuevo_(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const yo = persona_(ss, datos.codigo);
    if (!yo) return { error: 'Código no válido' };
    const titulo = String(datos.titulo || '').trim().slice(0, 120);
    if (!titulo) return { error: 'Falta decir qué hay que arreglar' };
    // Arreglo que ya se hizo y se pagó: el comité lo registra de una vez y queda cerrado.
    const yaPagado = !!datos.pagado;
    const monto = Number(datos.monto) || 0, proveedor = String(datos.proveedor || '').trim().slice(0, 80), fondo = String(datos.fondo || '');
    if (yaPagado) {
      if (yo.rol !== 'comite' && yo.rol !== 'admin') return { error: 'Solo el comité o el admin pueden registrar un arreglo ya pagado' };
      if (!/^\d{4}-\d{2}$/.test(datos.periodo || '')) return { error: 'Falta el mes en que se pagó' };
      if (!monto) return { error: 'Falta el monto pagado' };
      if (FONDOS_ARREGLO.indexOf(fondo) < 0) return { error: 'Elige de dónde salió la plata' };
    }
    const n = readTable_(ss, 'Arreglos').length + 1;
    const id = 'A' + ('00' + n).slice(-3);
    const arch = archivoArreglo_(id, 'reporte', datos);
    if (arch.error) return arch;
    const f = ahora_();
    const ref = String(datos.ref || '').slice(0, 300);
    appendRows_(ss, 'Arreglos', [[id, f, titulo, String(datos.detalle || '').slice(0, 1000), yo.depto, yo.nombre,
      yaPagado ? 'pagado' : 'reportado', yaPagado ? fondo : '', yaPagado ? monto : '', yaPagado ? proveedor : '', yaPagado ? datos.periodo : '', yaPagado ? ref : '', f]]);
    appendRows_(ss, 'ArreglosEventos', [[id, f, yo.nombre, yo.rol, 'reporte', String(datos.detalle || '').slice(0, 1000), '', '', yaPagado ? '' : arch.link]]);
    if (yaPagado) appendRows_(ss, 'ArreglosEventos', [[id, f, yo.nombre, yo.rol, 'pagado', 'Registrado ya hecho y pagado, con cargo a ' + fondo, monto, proveedor, arch.link]]);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Agrega un paso a la ficha. datos = { codigo, id, tipo, texto?, monto?, proveedor?, fondo?, periodo?, ref?, base64?, mimeType? }
 * nota / foto: cualquiera. cotizacion / hecho / pagado: comité o admin. aprobado / descartado / reabrir: solo comité.
 */
function arregloEvento_(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const yo = persona_(ss, datos.codigo);
    if (!yo) return { error: 'Código no válido' };
    const tipo = String(datos.tipo || '');
    const permisos = { nota: 'todos', foto: 'todos', cotizacion: 'carga', hecho: 'carga', aprobado: 'comite', pagado: 'carga', descartado: 'comite', reabrir: 'comite' };
    if (!permisos[tipo]) return { error: 'Acción no válida' };
    if (permisos[tipo] === 'carga' && yo.rol !== 'comite' && yo.rol !== 'admin') return { error: 'Solo el comité o el admin pueden hacer eso' };
    if (permisos[tipo] === 'comite' && yo.rol !== 'comite') return { error: 'Solo el comité puede hacer eso' };

    const sh = ss.getSheetByName('Arreglos');
    const vals = sh.getDataRange().getValues();
    const head = vals[0];
    const col = function (k) { return head.indexOf(k); };
    let fila = -1;
    for (let i = 1; i < vals.length; i++) if (String(vals[i][col('id')]) === String(datos.id)) { fila = i; break; }
    if (fila < 0) return { error: 'No encontré ese arreglo; recarga la página' };
    const r = vals[fila];
    const estado = String(r[col('estado')] || 'reportado');

    const monto = Number(datos.monto) || 0;
    const proveedor = String(datos.proveedor || '').trim().slice(0, 80);
    let texto = String(datos.texto || '').trim().slice(0, 1000);
    const cambios = {};
    if (tipo === 'nota' && !texto) return { error: 'Escribe algo' };
    if (tipo === 'foto' && !datos.base64) return { error: 'Falta el archivo' };
    if (tipo === 'cotizacion') {
      if (!monto || !proveedor) return { error: 'La cotización necesita proveedor y monto' };
      if (estado === 'reportado') cambios.estado = 'cotizando';
    }
    if (tipo === 'aprobado') {
      if (['pagado', 'descartado'].indexOf(estado) >= 0) return { error: 'Ese arreglo ya está cerrado' };
      if (!monto) return { error: 'Falta el monto aprobado' };
      const fondo = String(datos.fondo || '');
      if (FONDOS_ARREGLO.indexOf(fondo) < 0) return { error: 'Elige de dónde sale la plata' };
      cambios.estado = 'aprobado'; cambios.monto = monto; cambios.proveedor = proveedor; cambios.fondo = fondo;
      texto = texto || ('Se aprueba ' + (proveedor ? proveedor + ' por ' : '') + '$' + monto.toLocaleString('es-CL') + ', con cargo a ' + fondo);
    }
    if (tipo === 'hecho') { if (['pagado', 'descartado'].indexOf(estado) >= 0) return { error: 'Ese arreglo ya está cerrado' }; cambios.estado = 'hecho'; }
    if (tipo === 'pagado') {
      if (!/^\d{4}-\d{2}$/.test(datos.periodo || '')) return { error: 'Falta el mes en que se pagó' };
      cambios.estado = 'pagado'; cambios.pagoPeriodo = datos.periodo; cambios.pagoRef = String(datos.ref || '').slice(0, 300);
      if (monto) cambios.monto = monto;
      if (proveedor) cambios.proveedor = proveedor;
      if (FONDOS_ARREGLO.indexOf(String(datos.fondo || '')) >= 0) cambios.fondo = String(datos.fondo);
    }
    if (tipo === 'descartado') cambios.estado = 'descartado';
    if (tipo === 'reabrir') cambios.estado = 'reportado';

    const arch = archivoArreglo_(String(datos.id), tipo, datos);
    if (arch.error) return arch;
    const f = ahora_();
    cambios.actualizado = f;
    Object.keys(cambios).forEach(function (k) {
      const c = col(k);
      if (c < 0) return;
      const celda = sh.getRange(fila + 1, c + 1);
      if (typeof cambios[k] === 'string') celda.setNumberFormat('@');
      celda.setValue(cambios[k]);
    });
    appendRows_(ss, 'ArreglosEventos', [[String(datos.id), f, yo.nombre, yo.rol, tipo, texto,
      (tipo === 'cotizacion' || tipo === 'aprobado' || tipo === 'pagado') ? monto : '', proveedor, arch.link]]);
    return { ok: true, estado: cambios.estado || estado };
  } finally {
    lock.releaseLock();
  }
}

/** Misma subida por POST (para la web en GitHub Pages). Cuerpo: JSON con los campos de subirRespaldo. */
/** Todo lo que ve una persona al entrar (lo mismo que doGet ?todo=1). */
function todoPersona_(ss, yo) {
  LECTURAS_ = {}; // cada hoja se lee una vez aunque varias partes la usen
  const esCarga = yo.rol === 'comite' || yo.rol === 'admin';
  const out = todo_(ss, yo.depto, esCarga);
  out.yo = { id: yo.id, nombre: yo.nombre, depto: yo.depto, tipo: yo.tipo, rol: yo.rol };
  out.personas = personasVisibles_(ss, yo, esCarga);
  if (esCarga) out.invitaciones = readTable_(ss, 'Codigos').map(function (r) { return { depto: String(r.depto), codigo: String(r.codigo) }; });
  LECTURAS_ = null;
  return out;
}

/** Después de guardar, devuelve también los datos al día: la app no necesita hacer una segunda llamada. */
function doPost(e) {
  let datos;
  try { datos = JSON.parse(e.postData.contents); } catch (err) { return json_({ error: 'No se pudo leer el envío' }); }
  const res = accion_(datos);
  try {
    if (res && !res.error && datos.conTodo) {
      const ss = getSpreadsheet_(), yo = persona_(ss, datos.codigo);
      if (yo) res.todo = todoPersona_(ss, yo);
    }
  } catch (err) { /* si falla, la app recarga como antes */ }
  return json_(res);
}

function accion_(datos) {
  try {
    if (datos.accion === 'anuncio') return (publicarAnuncio_(datos));
    if (datos.accion === 'quitarAnuncio') return (quitarAnuncio_(datos));
    if (datos.accion === 'respuesta') return (responderAlerta_(datos));
    if (datos.accion === 'residentes') return (guardarResidentes_(datos));
    if (datos.accion === 'avisoPago') return (avisarPago_(datos));
    if (datos.accion === 'asignarPagador') return (asignarPagador_(datos));
    if (datos.accion === 'crearPersona') return (crearPersona_(datos));
    if (datos.accion === 'quitarPersona') return (quitarPersona_(datos));
    if (datos.accion === 'contacto') return (guardarContacto_(datos));
    if (datos.accion === 'docSubir') return (docSubir_(datos));
    if (datos.accion === 'docBorrar') return (docBorrar_(datos));
    if (datos.accion === 'cambiarInvitacion') return (cambiarInvitacion_(datos));
    if (datos.accion === 'arregloNuevo') return (arregloNuevo_(datos));
    if (datos.accion === 'arregloEvento') return (arregloEvento_(datos));
    if (datos.accion === 'obviar') return (obviar_(datos));
    return (subirRespaldo(datos));
  } catch (err) {
    return { error: 'No se pudo guardar: ' + err.message };
  }
}

function linksPorClave_(ss, periodo) {
  const out = {};
  readTable_(ss, 'Registro').forEach(function (r) {
    if (periodoTexto_(r.periodo) !== periodo || !r.clave) return;
    (out[r.clave] = out[r.clave] || []).push(r.link);
  });
  return out;
}

/* Página mínima de subida. Se abre en: URL de la app web + ?vista=subir */
const PAGINA_SUBIDA = `<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8">
<style>
  body{font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;max-width:560px;margin:0 auto;padding:20px;color:#1d1d1f;background:#fafaf7}
  h1{font-size:20px;margin:0 0 4px} p.sub{color:#666;margin:0 0 20px;font-size:14px}
  label{display:block;font-weight:600;font-size:14px;margin:16px 0 6px}
  input,select,textarea,button{width:100%;box-sizing:border-box;font-size:16px;padding:12px;border:1px solid #ccc;border-radius:10px;background:#fff}
  button{background:#1d1d1f;color:#fff;border:0;font-weight:600;margin-top:20px;cursor:pointer}
  button:disabled{opacity:.5} .oculto{display:none} .msg{margin-top:16px;padding:12px;border-radius:10px;font-size:14px}
  .ok{background:#e7f6ec} .err{background:#fdecec} .nota{font-size:13px;color:#666;margin-top:6px}
  img#vista{max-width:100%;margin-top:10px;border-radius:8px}
</style></head><body>
<h1>Subir respaldo</h1>
<p class="sub">Boletas, facturas o cotizaciones. Quedan en el Drive del edificio y no se pueden borrar desde aquí.</p>

<div id="paso1">
  <label for="codigo">Código de carga</label>
  <input id="codigo" autocomplete="off" autocapitalize="characters" placeholder="C-XXXXXX">
  <button id="entrar">Entrar</button>
</div>

<div id="paso2" class="oculto">
  <p class="sub" id="hola"></p>
  <label for="mes">Mes</label>
  <select id="mes"></select>
  <label for="egreso">Egreso</label>
  <select id="egreso"></select>
  <div id="otroBox" class="oculto">
    <label for="desc">¿Qué es?</label>
    <input id="desc" placeholder="Ej: cotización renovación caldera">
  </div>
  <label for="archivo">Foto o PDF</label>
  <input id="archivo" type="file" accept="image/*,application/pdf">
  <div class="nota">Las fotos se achican antes de subir (máx. 1600 px).</div>
  <img id="vista" class="oculto" alt="">
  <button id="subir">Subir</button>
</div>
<div id="msg"></div>

<script>
var datos = null, codigo = '';
var $ = function (id) { return document.getElementById(id); };
function aviso(texto, ok) { var m = $('msg'); m.className = 'msg ' + (ok ? 'ok' : 'err'); m.textContent = texto; }

$('entrar').addEventListener('click', function () {
  codigo = $('codigo').value.trim();
  $('entrar').disabled = true;
  google.script.run.withSuccessHandler(function (r) {
    $('entrar').disabled = false;
    if (r.error) return aviso(r.error, false);
    datos = r; $('msg').className = ''; $('msg').textContent = '';
    $('hola').textContent = 'Subiendo como: ' + r.quien;
    var mes = $('mes'); mes.innerHTML = '';
    r.periodos.forEach(function (p) { var o = document.createElement('option'); o.value = p; o.textContent = p; mes.appendChild(o); });
    llenarEgresos();
    $('paso1').classList.add('oculto'); $('paso2').classList.remove('oculto');
  }).withFailureHandler(function () { $('entrar').disabled = false; aviso('No hubo conexión, intenta de nuevo', false); }).listarParaCarga(codigo);
});

function llenarEgresos() {
  var sel = $('egreso'); sel.innerHTML = '';
  datos.egresos.filter(function (e) { return e.periodo === $('mes').value; }).forEach(function (e) {
    var o = document.createElement('option'); o.value = e.clave; o.textContent = e.texto; sel.appendChild(o);
  });
  var o = document.createElement('option'); o.value = ''; o.textContent = 'Otro (fondos, cotizaciones, algo que no está en la lista)'; sel.appendChild(o);
  $('otroBox').classList.toggle('oculto', sel.value !== '');
}
$('mes').addEventListener('change', llenarEgresos);
$('egreso').addEventListener('change', function () { $('otroBox').classList.toggle('oculto', $('egreso').value !== ''); });

$('archivo').addEventListener('change', function () {
  var f = $('archivo').files[0], v = $('vista');
  if (f && f.type.indexOf('image/') === 0) { v.src = URL.createObjectURL(f); v.classList.remove('oculto'); }
  else v.classList.add('oculto');
});

function achicar(file) {
  return new Promise(function (ok, mal) {
    if (file.type === 'application/pdf') {
      var r = new FileReader(); r.onload = function () { ok({ base64: r.result.split(',')[1], mimeType: 'application/pdf' }); }; r.onerror = mal; r.readAsDataURL(file); return;
    }
    var img = new Image();
    img.onload = function () {
      var max = 1600, k = Math.min(1, max / Math.max(img.width, img.height));
      var c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      ok({ base64: c.toDataURL('image/jpeg', 0.8).split(',')[1], mimeType: 'image/jpeg' });
    };
    img.onerror = function () { mal(new Error('No pude leer la imagen')); };
    img.src = URL.createObjectURL(file);
  });
}

$('subir').addEventListener('click', function () {
  var f = $('archivo').files[0];
  if (!f) return aviso('Elige una foto o un PDF', false);
  if ($('egreso').value === '' && !$('desc').value.trim()) return aviso('Cuenta brevemente qué es el documento', false);
  $('subir').disabled = true; aviso('Subiendo…', true);
  achicar(f).then(function (a) {
    google.script.run.withSuccessHandler(function (r) {
      $('subir').disabled = false;
      if (r.error) return aviso(r.error, false);
      aviso('Listo. Quedó guardado como ' + r.nombre, true);
      $('archivo').value = ''; $('vista').classList.add('oculto'); $('desc').value = '';
      google.script.run.withSuccessHandler(function (d) { if (!d.error) { datos = d; llenarEgresos(); } }).listarParaCarga(codigo);
    }).withFailureHandler(function () { $('subir').disabled = false; aviso('Falló la subida, intenta de nuevo', false); })
      .subirRespaldo({ codigo: codigo, periodo: $('mes').value, clave: $('egreso').value, descripcion: $('desc').value.trim(),
        nombre: f.name, mimeType: a.mimeType, base64: a.base64 });
  }).catch(function (e) { $('subir').disabled = false; aviso(e.message, false); });
});
</script></body></html>`;

/* =========================================================================
 * 4. PLANILLA Y DRIVE
 * ========================================================================= */

const HOJAS = {
  Informes: ['periodo', 'fechaEmision', 'totalGastos', 'totalFondo', 'totalCobrado', 'costoM3', 'archivos', 'asunto', 'fechaCorreo', 'mensajeId', 'carpetaRespaldos'],
  Egresos: ['periodo', 'item', 'categoria', 'proveedor', 'documento', 'egreso', 'descripcion', 'monto', 'soloInformativo', 'respaldo'],
  Cobros: ['periodo', 'depto', 'propietario', 'prorrateoPct', 'gcNeto', 'fondoReserva', 'totalGc', 'aguaCaliente', 'calefaccion', 'cuotaExtra', 'cuotaExtraDetalle', 'fondoReparacion', 'multa', 'gastoMes', 'saldoAnterior', 'total'],
  Pagos: ['periodo', 'depto', 'boleta', 'fecha', 'monto', 'totalAPagarAviso'],
  Gas: ['periodo', 'depto', 'lecturaAnterior', 'lecturaActual', 'consumoM3', 'm3Prorrateo', 'aguaCaliente', 'calefaccion', 'totalGas'],
  Fondos: ['periodo', 'fondo', 'concepto', 'monto'],
  Alertas: ['periodo', 'tipo', 'detalle'],
  Codigos: ['depto', 'codigo'],
  CodigosCarga: ['quien', 'codigo'],
  Registro: ['fecha', 'quien', 'periodo', 'clave', 'egreso', 'descripcion', 'archivo', 'link'],
  Obviados: ['fecha', 'quien', 'periodo', 'clave', 'proveedor', 'alcance', 'motivo'],
  Procesados: ['mensajeId', 'fecha', 'asunto', 'periodo'],
  Anuncios: ['fecha', 'quien', 'texto', 'visible', 'correos'],
  Respuestas: ['fecha', 'quien', 'periodo', 'detalle', 'estado', 'nota'],
  Residentes: ['depto', 'nombre', 'tipo'],
  Config: ['clave', 'valor', 'nota'],
  PagosAvisados: ['fecha', 'depto', 'periodo', 'monto', 'fechaPago', 'link', 'estado', 'nota'],
  Transferencias: ['mensajeId', 'fechaCorreo', 'fecha', 'banco', 'ordenante', 'rutOrigen', 'monto', 'mensaje', 'depto', 'periodo', 'como'],
  Pagadores: ['ordenante', 'depto', 'nota'],
  Personas: ['id', 'codigo', 'nombre', 'depto', 'tipo', 'rol', 'creado', 'creadoPor', 'activo', 'telefono', 'correo', 'mostrar'],
  Arreglos: ['id', 'creado', 'titulo', 'detalle', 'depto', 'reportadoPor', 'estado', 'fondo', 'monto', 'proveedor', 'pagoPeriodo', 'pagoRef', 'actualizado'],
  ArreglosEventos: ['idArreglo', 'fecha', 'quien', 'rol', 'tipo', 'texto', 'monto', 'proveedor', 'link'],
};

// Datos que el comité completa en la pestaña Config (se agregan solos si faltan).
const CONFIG_CLAVES = [
  ['banco', 'Banco de la cuenta del edificio'],
  ['tipoCuenta', 'Cuenta corriente, vista, etc.'],
  ['numeroCuenta', 'Número de cuenta'],
  ['titular', 'Nombre del titular (comunidad)'],
  ['rut', 'RUT del titular'],
  ['correo', 'Correo para enviar el comprobante'],
  ['transferenciasTodas', 'si = anotar TODA transferencia recibida (cuenta del edificio). Vacío = solo las que mencionan depto o gastos comunes, o de pagadores conocidos (prueba en cuenta personal).'],
];

let SS_ = null; // la planilla, abierta una sola vez por llamada
/** Para ejecutar a mano si borraste o renombraste una pestaña: vuelve a revisar todas las hojas. */
function revisarHojas() { PropertiesService.getScriptProperties().deleteProperty('HOJAS_FIRMA'); SS_ = null; getSpreadsheet_(); }
function getSpreadsheet_() {
  if (SS_) return SS_;
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  let ss = id ? SpreadsheetApp.openById(id) : null;
  if (!ss) {
    ss = SpreadsheetApp.create(CONFIG.SHEET_NAME);
    props.setProperty('SHEET_ID', ss.getId());
  }
  // Revisar las ~25 pestañas toma tiempo: solo se hace cuando cambia la lista de hojas o columnas (versión nueva del código).
  const firma = String(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(HOJAS)).join(','));
  if (props.getProperty('HOJAS_FIRMA') === firma && ss.getSheets().length >= Object.keys(HOJAS).length) { SS_ = ss; return ss; }
  Object.keys(HOJAS).forEach(function (n) {
    let sh = ss.getSheetByName(n);
    if (sh) {
      // Si una versión nueva agregó columnas, se actualiza el encabezado.
      const ancho = Math.max(sh.getLastColumn(), HOJAS[n].length);
      const actual = sh.getRange(1, 1, 1, ancho).getValues()[0].map(String);
      if (actual.slice(0, HOJAS[n].length).join('|') !== HOJAS[n].join('|')) {
        sh.getRange(1, 1, 1, ancho).clearContent();
        sh.getRange(1, 1, 1, HOJAS[n].length).setValues([HOJAS[n]]).setFontWeight('bold');
      }
    }
    if (!sh) {
      sh = ss.insertSheet(n);
      sh.getRange(1, 1, 1, HOJAS[n].length).setValues([HOJAS[n]]).setFontWeight('bold');
      sh.setFrozenRows(1);
      if (n === 'CodigosCarga') {
        sh.getRange(2, 1, 2, 2).setValues([
          ['Comité', 'C-' + Utilities.getUuid().slice(0, 6).toUpperCase()],
          ['Admin', 'A-' + Utilities.getUuid().slice(0, 6).toUpperCase()],
        ]);
      }
      if (n === 'Residentes') {
        // Se llena una vez con los nombres del último aviso; después se edita a mano.
        const cob = readTable_(ss, 'Cobros');
        const ult = cob.map(function (r) { return periodoTexto_(r.periodo); }).sort().pop();
        const filas = [];
        cob.filter(function (r) { return periodoTexto_(r.periodo) === ult; }).forEach(function (r) {
          String(r.propietario || '').split('/').forEach(function (nom, i) {
            nom = nom.trim();
            if (nom) filas.push([String(r.depto), nom.toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); }), i === 0 ? 'propietario' : 'residente']);
          });
        });
        if (filas.length) sh.getRange(2, 1, filas.length, 3).setNumberFormat('@').setValues(filas);
      }
      if (n === 'Config') {
        sh.getRange(2, 1, 1, 3).setValues([['diaVencimiento', '', 'Día del mes en que vence el pago (ej. 10). Vacío = no se muestra.']]);
      }
      if (n === 'Codigos') {
        sh.getRange(2, 1, CONFIG.DEPTOS.length, 2).setValues(CONFIG.DEPTOS.map(function (d) {
          return [d, Utilities.getUuid().slice(0, 6).toUpperCase()];
        }));
      }
    }
  });
  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && ss.getSheets().length > 1) ss.deleteSheet(hoja1);
  props.setProperty('HOJAS_FIRMA', firma);
  SS_ = ss;
  return ss;
}

function escribirInforme_(ss, inf) {
  // Idempotente: si el periodo ya existía, se reemplaza.
  ['Informes', 'Egresos', 'Cobros', 'Pagos', 'Gas', 'Fondos', 'Alertas'].forEach(function (n) { borrarPeriodo_(ss, n, inf.periodo); });
  const fila = function (n, obj) { return HOJAS[n].map(function (k) { return k === 'periodo' ? inf.periodo : (obj[k] === undefined || obj[k] === null ? '' : obj[k]); }); };
  appendRows_(ss, 'Informes', [fila('Informes', Object.assign({}, inf, { archivos: inf.archivos.join(', ') }))]);
  // Los links de respaldo viven en la pestaña Registro: se vuelven a pegar al reescribir el mes.
  const links = linksPorClave_(ss, inf.periodo);
  inf.egresos.forEach(function (e) { e.respaldo = (links[claveEgreso_(inf.periodo, e)] || []).join('\n'); });
  appendRows_(ss, 'Egresos', inf.egresos.map(function (o) { return fila('Egresos', o); }));
  appendRows_(ss, 'Cobros', inf.cobros.map(function (o) { return fila('Cobros', o); }));
  appendRows_(ss, 'Pagos', inf.pagos.map(function (o) { return fila('Pagos', o); }));
  appendRows_(ss, 'Gas', inf.gas.map(function (o) { return fila('Gas', o); }));
  appendRows_(ss, 'Fondos', inf.fondos.map(function (o) { return fila('Fondos', o); }));
  appendRows_(ss, 'Alertas', inf.alertas.map(function (o) { return fila('Alertas', o); }));
}

function guardarOriginales_(periodo, archivos, fecha) {
  const raiz = carpeta_(DriveApp.getRootFolder(), CONFIG.DRIVE_FOLDER);
  const mes = carpeta_(raiz, periodo);
  archivos.forEach(function (a) {
    // Si ya hay un archivo con el mismo nombre (otra versión del mismo mes), se guarda también con la fecha del correo adelante.
    const nombre = mes.getFilesByName(a.nombre).hasNext() && fecha ? Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'yyyy-MM-dd') + ' ' + a.nombre : a.nombre;
    if (!mes.getFilesByName(nombre).hasNext()) mes.createFile(a.original.setName(nombre));
  });
  return mes.getUrl();
}

function carpeta_(padre, nombre) {
  const it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}

function borrarPeriodo_(ss, nombre, periodo) {
  // Reescribe la hoja sin las filas del periodo (más rápido que borrar fila por fila).
  const sh = ss.getSheetByName(nombre);
  const n = sh.getLastRow();
  if (n < 2) return;
  const rango = sh.getRange(2, 1, n - 1, sh.getLastColumn());
  const vals = rango.getValues();
  const quedan = vals.filter(function (r) { return periodoTexto_(r[0]) !== periodo; });
  if (quedan.length === vals.length) return;
  rango.clearContent();
  if (quedan.length) sh.getRange(2, 1, quedan.length, quedan[0].length).setValues(quedan);
}


function fechaCorreo_(v) {
  if (v instanceof Date) return v;
  if (/^\d{4}-\d{2}-\d{2}T/.test(String(v))) return new Date(v);
  const m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1], 23, 59) : null;
}
function fechaCorta_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd-MM-yyyy'); }
function mismoDia_(a, b) { return fechaCorta_(a) === fechaCorta_(b); }

/** Vuelve a leer un mes desde cero (por ejemplo, si el admin lo reenvió corregido). Uso: reprocesarMes('2026-09'). */
function reprocesarMes(periodo) {
  const ss = getSpreadsheet_();
  ['Informes', 'Egresos', 'Cobros', 'Pagos', 'Gas', 'Fondos', 'Alertas', 'Procesados'].forEach(function (n) {
    const sh = ss.getSheetByName(n), last = sh.getLastRow();
    if (last < 2) return;
    const col = n === 'Procesados' ? 4 : 1;
    const vals = sh.getRange(2, col, last - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) if (periodoTexto_(vals[i][0]).indexOf(periodo) === 0) sh.deleteRow(i + 2);
  });
  procesarCorreos();
}
function reprocesarSeptiembre2026() { reprocesarMes('2026-09'); }

/** Sheets a veces convierte "2026-10" en fecha; esto lo devuelve a texto AAAA-MM. */
function periodoTexto_(v) {
  if (v instanceof Date) return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2);
  return String(v).trim();
}

/** Borra todos los datos leídos (no toca los códigos) para volver a procesar desde cero. */
function reiniciar() {
  const ss = getSpreadsheet_();
  ['Informes', 'Egresos', 'Cobros', 'Pagos', 'Gas', 'Fondos', 'Alertas', 'Procesados'].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  });
  Logger.log('Planilla limpia. Ahora ejecuta procesarCorreos.');
}

function appendRows_(ss, nombre, rows) {
  if (!rows.length) return;
  const sh = ss.getSheetByName(nombre);
  const fila0 = sh.getLastRow() + 1;
  // Las columnas de texto (periodo, boleta, fechas) quedan como texto plano para que Sheets no las transforme.
  rows[0].forEach(function (v, i) {
    if (typeof v === 'string') sh.getRange(fila0, i + 1, rows.length, 1).setNumberFormat('@');
  });
  sh.getRange(fila0, 1, rows.length, rows[0].length).setValues(rows);
}

function readColumn_(ss, nombre, col) {
  const sh = ss.getSheetByName(nombre);
  const n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, col + 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); });
}

let LECTURAS_ = null; // memoria de hojas leídas, solo mientras se arma la respuesta (no se usa al escribir)
function readTable_(ss, nombre) {
  let vals = LECTURAS_ && LECTURAS_[nombre];
  if (!vals) { vals = ss.getSheetByName(nombre).getDataRange().getValues(); if (LECTURAS_) LECTURAS_[nombre] = vals; }
  const head = vals[0] || [];
  return vals.slice(1).map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = r[i] instanceof Date ? r[i].toISOString() : r[i]; });
    return o;
  });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Para pruebas fuera de Google (Node). Apps Script ignora esto.
if (typeof module !== 'undefined') module.exports = { leerComprobante: leerComprobante, calcularContinuidad: calcularContinuidad, construirInforme: construirInforme, emfRows: emfRows, docxTables: docxTables, num: num };

/** Ejecutar UNA VEZ a mano desde el editor (elegir "autorizarCorreo" y Ejecutar): Google pide el permiso para enviar correos
 *  y te llega un anuncio de prueba a ti mismo, para ver el diseño. */
function autorizarCorreo() {
  const yo = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: yo, name: 'Comunidad Holanda 634', subject: 'Holanda 634 · Prueba de anuncio',
    body: 'Prueba del correo de anuncios.',
    htmlBody: htmlAnuncio_('Prueba de anuncio', 'Si ves este correo, los anuncios ya pueden salir por correo.\n\nCupo que queda hoy: ' + MailApp.getRemainingDailyQuota() + ' correos.', 'App del edificio', fechaLarga_(new Date()), urlApp_(getSpreadsheet_())) });
  Logger.log('Listo: revisa ' + yo);
}
