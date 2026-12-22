/**
 * Estaciones autorizadas - Expreso Diemar
 * Va dentro de la planilla: Extensiones > Apps Script.
 * Responde a la app de los choferes y agrega el menú "Estaciones" a la planilla.
 */
const HOJAS = { choferes: 'Choferes', provincia: 'Por provincia', estacion: 'Por estación', catalogo: 'Estaciones' };
const DIAS_SESION = 90;
const MAX_INTENTOS = 5;

const limpio = v => String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').trim();
const llano = v => limpio(v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
const claveDe = v => llano(v).replace(/[^A-Z0-9]/g, '').slice(0, 20);
const numero = v => typeof v === 'number' ? v : Number(limpio(v).replace(',', '.') || NaN);
const esSi = v => ['SI', 'X'].includes(llano(v));

function hoja(nombre) {
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
  if (!h) throw new Error('Falta la hoja "' + nombre + '".');
  return h;
}

// ---------- Lo que consulta la app ----------

function doGet() {
  return responder({ ok: true });
}

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.accion === 'login') return responder(login(p.patente, p.pin));
    if (p.accion === 'mias') return responder(mias(p.token));
    return responder({ error: 'Pedido desconocido.' });
  } catch (err) {
    console.error(err);
    return responder({ error: 'El servidor no pudo responder. Probá de nuevo en un rato.', falla: true });
  }
}

function responder(datos) {
  return ContentService.createTextOutput(JSON.stringify(datos)).setMimeType(ContentService.MimeType.JSON);
}

function leerChoferes() {
  return hoja(HOJAS.choferes).getDataRange().getDisplayValues().slice(1).map((f, i) => ({
    fila: i + 2, nombre: limpio(f[0]), patente: limpio(f[1]), pin: limpio(f[5]), activo: llano(f[6]) !== 'NO',
  })).filter(c => c.nombre);
}

function login(patente, pin) {
  const k = claveDe(patente), cache = CacheService.getScriptCache(), llave = 'intentos:' + k;
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    const intentos = Number(cache.get(llave) || 0);
    if (intentos >= MAX_INTENTOS) return { error: 'Demasiados intentos. Esperá 15 minutos y probá de nuevo.' };
    const c = leerChoferes().find(x => x.activo && k && claveDe(x.patente) === k && /^\d{6}$/.test(x.pin) && x.pin === limpio(pin));
    if (!c) {
      cache.put(llave, String(intentos + 1), 900);
      return { error: 'Patente o PIN incorrectos.' };
    }
    cache.remove(llave);
    const vence = Date.now() + DIAS_SESION * 86400000;
    const datos = Utilities.base64EncodeWebSafe(JSON.stringify([c.nombre, vence]), Utilities.Charset.UTF_8);
    return { token: datos + '.' + firmar(datos, c.pin) };
  } finally {
    candado.releaseLock();
  }
}

// La firma incluye el PIN: si lo cambiás en la planilla, se cierra la sesión de ese chofer.
function firmar(datos, pin) {
  const props = PropertiesService.getScriptProperties();
  let secreto = props.getProperty('SECRETO');
  if (!secreto) {
    secreto = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('SECRETO', secreto);
  }
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(datos + '|' + pin, secreto));
}

function choferDe(token) {
  const [datos, firma] = String(token || '').split('.');
  if (!datos || !firma) return null;
  let nombre, vence;
  try {
    [nombre, vence] = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(datos)).getDataAsString('UTF-8'));
  } catch (e) { return null; }
  if (!(vence > Date.now())) return null;
  return leerChoferes().find(c => c.activo && c.nombre === nombre && firmar(datos, c.pin) === firma) || null;
}

function mias(token) {
  const c = choferDe(token);
  if (!c) return { error: 'sesion' };
  const columna = h => {
    const v = h.getDataRange().getValues();
    const n = v[0].findIndex((t, i) => i > 1 && llano(t) === llano(c.nombre));
    return n < 0 ? [] : v.slice(1).map(f => [f[0], f[n]]);
  };
  const provincias = new Set(columna(hoja(HOJAS.provincia)).filter(f => esSi(f[1])).map(f => llano(f[0])));
  const puntuales = {};
  columna(hoja(HOJAS.estacion)).forEach(([codigo, v]) => {
    if (esSi(v)) puntuales[limpio(codigo)] = true;
    else if (llano(v) === 'NO') puntuales[limpio(codigo)] = false;
  });
  const estaciones = leerEstaciones().filter(e => {
    if (!e.valida) return false;
    const p = puntuales[e.codigo];
    return p === undefined ? provincias.has(llano(e.provincia)) : p; // lo puntual le gana a la provincia
  }).map(({ codigo, nombre, direccion, ciudad, provincia, lat, lon }) => ({ codigo, nombre, direccion, ciudad, provincia, lat, lon }));
  return { chofer: c.nombre, patente: c.patente, estaciones };
}

function leerEstaciones() {
  return hoja(HOJAS.catalogo).getDataRange().getValues().slice(1).map((f, i) => {
    const lat = numero(f[5]), lon = numero(f[6]);
    return {
      fila: i + 2, codigo: limpio(f[0]), nombre: limpio(f[1]), direccion: limpio(f[2]), ciudad: limpio(f[3]), provincia: limpio(f[4]),
      lat, lon, valida: lat > -56 && lat < -21 && lon > -74 && lon < -53,
    };
  }).filter(e => e.codigo || e.nombre);
}

// ---------- Menú de la planilla ----------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Estaciones')
    .addItem('Revisar y sumar altas', 'revisar')
    .addToUi();
}

// Genera los PIN que faltan, agrega la columna de los choferes nuevos y la fila de las estaciones nuevas, y avisa los errores.
function revisar() {
  const pines = completarPines();
  const choferes = leerChoferes(), estaciones = leerEstaciones(), errores = [], altas = [];

  const repetidos = (lista, clave, texto) => {
    const vistos = new Set();
    lista.forEach(x => {
      const k = clave(x);
      if (k && vistos.has(k)) errores.push(texto(x));
      vistos.add(k);
    });
  };
  repetidos(choferes, c => llano(c.nombre), c => `Choferes, fila ${c.fila}: ${c.nombre} está repetido.`);
  repetidos(choferes, c => claveDe(c.patente), c => `Choferes, fila ${c.fila}: la patente ${c.patente} está repetida.`);
  repetidos(estaciones, e => e.codigo, e => `Estaciones, fila ${e.fila}: el código ${e.codigo} está repetido.`);
  choferes.forEach(c => {
    if (!claveDe(c.patente)) errores.push(`Choferes, fila ${c.fila}: a ${c.nombre} le falta la patente.`);
    if (!/^\d{6}$/.test(c.pin)) errores.push(`Choferes, fila ${c.fila}: el PIN de ${c.nombre} tiene que ser de 6 números.`);
  });

  const hp = hoja(HOJAS.provincia), he = hoja(HOJAS.estacion);
  const provincias = new Set(hp.getDataRange().getValues().slice(1).map(f => llano(f[0])));
  estaciones.forEach(e => {
    if (!e.codigo) errores.push(`Estaciones, fila ${e.fila}: falta el código.`);
    if (!e.valida) errores.push(`Estaciones, fila ${e.fila}: la latitud o la longitud no cae en la Argentina.`);
    if (!provincias.has(llano(e.provincia))) errores.push(`Estaciones, fila ${e.fila}: provincia no reconocida (${e.provincia || 'vacía'}).`);
  });

  const enGrilla = new Set(he.getDataRange().getValues().slice(1).map(f => limpio(f[0])));
  const nuevas = estaciones.filter(e => e.codigo && !enGrilla.has(e.codigo));
  if (nuevas.length) {
    const ultima = he.getLastRow(), ancho = he.getLastColumn();
    he.insertRowsAfter(ultima, nuevas.length);
    copiarEstilo(he.getRange(ultima, 1, 1, ancho), he.getRange(ultima + 1, 1, nuevas.length, ancho));
    he.getRange(ultima + 1, 1, nuevas.length, 4).setValues(nuevas.map(e => [numero(e.codigo) || e.codigo, e.nombre, e.ciudad, e.provincia]));
    altas.push(...nuevas.map(e => e.nombre));
  }

  [[hp, 3], [he, 5]].forEach(([h, desde]) => {
    const v = h.getDataRange().getValues(), titulos = v[0].slice(desde - 1).map(llano);
    titulos.forEach((t, i) => {
      if (t && !choferes.some(c => llano(c.nombre) === t)) errores.push(`${h.getName()}: ${t} tiene columna pero no está en Choferes.`);
      else if (t && titulos.indexOf(t) !== i) errores.push(`${h.getName()}: ${t} tiene dos columnas.`);
    });
    v.slice(1).forEach((f, i) => f.slice(desde - 1).forEach((x, j) => {
      if (!['', 'SI', 'NO', 'X'].includes(llano(x))) errores.push(`${h.getName()}, celda ${h.getRange(i + 2, j + desde).getA1Notation()}: dice "${x}". Tiene que ser SI, NO o vacío.`);
    }));
    const faltan = [...new Set(choferes.map(c => c.nombre))].filter(n => !titulos.includes(llano(n)));
    if (faltan.length) {
      const ultima = h.getLastColumn(), alto = h.getLastRow();
      h.insertColumnsAfter(ultima, faltan.length);
      copiarEstilo(h.getRange(1, ultima, alto, 1), h.getRange(1, ultima + 1, alto, faltan.length));
      h.setColumnWidths(ultima + 1, faltan.length, h.getColumnWidth(ultima));
      h.getRange(1, ultima + 1, 1, faltan.length).setValues([faltan]);
      if (h === hp) altas.push(...faltan);
    }
  });

  SpreadsheetApp.getUi().alert([
    pines ? `PIN nuevos generados: ${pines}. Están en la hoja "${HOJAS.choferes}".` : 'No faltaba ningún PIN.',
    altas.length ? 'Agregados a las grillas: ' + altas.join(', ') + '.' : 'No había altas para sumar.',
    errores.length ? `Para corregir (${errores.length}):\n` + errores.slice(0, 25).join('\n') : 'No hay errores.',
  ].join('\n\n'));
}

// Le pone un PIN al azar a cada chofer que no tiene.
function completarPines() {
  const h = hoja(HOJAS.choferes), choferes = leerChoferes();
  const usados = new Set(choferes.map(c => c.pin)), sinPin = choferes.filter(c => !c.pin);
  sinPin.forEach(c => {
    let pin;
    do pin = String(100000 + parseInt(Utilities.getUuid().slice(0, 8), 16) % 900000); while (usados.has(pin));
    usados.add(pin);
    h.getRange(c.fila, 6).setNumberFormat('@').setValue(pin);
  });
  if (sinPin.length) SpreadsheetApp.flush();
  return sinPin.length;
}

function copiarEstilo(origen, destino) {
  origen.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  origen.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
}
