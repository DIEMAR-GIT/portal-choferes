// Arma y lee el Excel de habilitaciones. Lo usa admin.html.
(function (raiz) {
  const PROVINCIAS = ['Buenos Aires', 'Capital Federal', 'Catamarca', 'Chaco', 'Chubut', 'Córdoba', 'Corrientes',
    'Entre Ríos', 'Formosa', 'Jujuy', 'La Pampa', 'La Rioja', 'Mendoza', 'Misiones', 'Neuquén', 'Río Negro', 'Salta',
    'San Juan', 'San Luis', 'Santa Cruz', 'Santa Fe', 'Santiago del Estero', 'Tierra del Fuego', 'Tucumán'];
  const llano = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
  const provincia = s => PROVINCIAS.find(p => llano(p) === llano(s));

  const H = { inst: 'Instrucciones', cho: 'Choferes', prov: 'Por provincia', est: 'Por estación', cat: 'Estaciones' };
  const AZUL = 'FF1F3A5F';

  function encabezado(ws, giradosDesde) {
    const f = ws.getRow(1);
    f.eachCell((c, n) => {
      c.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AZUL } };
      c.alignment = giradosDesde && n >= giradosDesde
        ? { textRotation: 90, horizontal: 'center', vertical: 'bottom' }
        : { vertical: 'bottom', horizontal: 'left', wrapText: true };
    });
    if (giradosDesde) f.height = 165;
  }

  function grilla(ws, desdeCol, filas, cant) {
    if (!cant || !filas) return;
    const ref = `${ws.getColumn(desdeCol).letter}2:${ws.getColumn(desdeCol + cant - 1).letter}${filas + 1}`;
    ws.dataValidations.add(ref, {
      type: 'list', allowBlank: true, formulae: ['"SI,NO"'], showErrorMessage: true,
      errorTitle: 'Valor no válido', error: 'Poné SI, NO o dejalo vacío.',
    });
    const regla = (txt, bg, fg, priority) => ({
      type: 'cellIs', operator: 'equal', formulae: [`"${txt}"`], priority,
      style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: bg } }, font: { color: { argb: fg }, bold: true } },
    });
    ws.addConditionalFormatting({ ref, rules: [regla('SI', 'FFC6EFCE', 'FF006100', 1), regla('NO', 'FFFFC7CE', 'FF9C0006', 2)] });
    for (let i = 0; i < cant; i++) {
      const col = ws.getColumn(desdeCol + i);
      col.width = 5;
      for (let f = 2; f <= filas + 1; f++) ws.getCell(f, desdeCol + i).alignment = { horizontal: 'center' };
    }
  }

  function armar(ExcelJS, { choferes, estaciones }) {
    const wb = new ExcelJS.Workbook();
    const n = choferes.length;

    const i = wb.addWorksheet(H.inst, { views: [{ showGridLines: false }] });
    i.getColumn(1).width = 100;
    [['Estaciones autorizadas por chofer', 1],
      ['Cómo habilitar', 2],
      ['Hoja "Por provincia": SI habilita al chofer en todas las estaciones de esa provincia.'],
      ['Hoja "Por estación": SI habilita una estación puntual. NO la bloquea, aunque la provincia esté habilitada.'],
      ['Vacío en las dos hojas = no autorizada. Lo que diga "Por estación" le gana a "Por provincia".'],
      ['Para cargar rápido: filtrá, escribí SI en una celda y arrastrala hacia abajo o hacia el costado.'],
      ['Choferes', 2],
      ['El chofer entra a la app con la patente de su unidad y el PIN de 6 números de la hoja "Choferes".'],
      ['PIN vacío = sigue con el que ya tenía. Para cambiarlo, escribí uno nuevo.'],
      ['Chofer nuevo: agregalo en "Choferes" con PIN, subí el Excel y volvé a descargarlo: aparece con su columna.'],
      ['Baja: poné NO en "Activo" o borrá la fila y también sus columnas en las otras dos hojas.'],
      ['Estaciones', 2],
      ['Para sumar una estación, agregala en la hoja "Estaciones" con un código que no exista. Mismo procedimiento.'],
      ['Cuando termines', 2],
      ['Guardá el archivo y subilo en el panel de administración. Hasta que no lo subas, la app no cambia.'],
      ['Este archivo tiene los PIN: no lo compartas con los choferes.'],
    ].forEach(([t, nivel]) => {
      const c = i.addRow([t]).getCell(1);
      c.alignment = { wrapText: true, vertical: 'middle' };
      if (nivel) c.font = { name: 'Calibri', bold: true, size: nivel === 1 ? 18 : 13, color: { argb: AZUL } };
      if (nivel === 2) i.lastRow.height = 28;
    });

    const c = wb.addWorksheet(H.cho, { views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
    c.columns = [['Chofer', 28], ['Patente', 13], ['Interno', 10], ['Residencia', 12], ['Uso', 22], ['PIN', 11], ['Activo', 9]]
      .map(([header, width]) => ({ header, width }));
    choferes.forEach(x => c.addRow([x.nombre, x.patente, x.interno, x.residencia, x.uso, x.pin || null, x.activo === false ? 'NO' : 'SI']));
    c.getColumn(6).numFmt = '@';
    c.dataValidations.add('G2:G500', { type: 'list', allowBlank: true, formulae: ['"SI,NO"'] });
    c.autoFilter = `A1:G${n + 1}`;
    encabezado(c);

    const nombres = choferes.map(x => x.nombre);
    const p = wb.addWorksheet(H.prov, { views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }] });
    p.addRow(['Provincia', 'Cantidad de estaciones', ...nombres]);
    p.getColumn(1).width = 22; p.getColumn(2).width = 13;
    PROVINCIAS.forEach((pr, k) => p.addRow([pr, { formula: `COUNTIF('${H.cat}'!$E:$E,A${k + 2})`, result: estaciones.filter(e => e.provincia === pr).length },
      ...choferes.map(x => (x.provincias || []).includes(pr) ? 'SI' : null)]));
    encabezado(p, 3); grilla(p, 3, PROVINCIAS.length, n);

    const e = wb.addWorksheet(H.est, { views: [{ state: 'frozen', xSplit: 4, ySplit: 1 }] });
    e.addRow(['Código', 'Estación', 'Ciudad', 'Provincia', ...nombres]);
    [10, 36, 24, 20].forEach((w, k) => { e.getColumn(k + 1).width = w; });
    estaciones.forEach(s => e.addRow([s.codigo, s.nombre, s.ciudad, s.provincia, ...choferes.map(x => {
      const v = (x.estaciones || {})[s.codigo];
      return v === undefined ? null : v ? 'SI' : 'NO';
    })]));
    encabezado(e, 5); grilla(e, 5, estaciones.length, n);
    e.autoFilter = { from: { row: 1, column: 1 }, to: { row: estaciones.length + 1, column: 4 } };

    const k = wb.addWorksheet(H.cat, { views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }] });
    k.columns = [['Código', 10], ['Estación', 36], ['Dirección', 48], ['Ciudad', 24], ['Provincia', 20], ['Latitud', 13], ['Longitud', 13]]
      .map(([header, width]) => ({ header, width }));
    estaciones.forEach(s => k.addRow([s.codigo, s.nombre, s.direccion, s.ciudad, s.provincia, s.lat, s.lon]));
    k.autoFilter = `A1:G${estaciones.length + 1}`;
    encabezado(k);
    return wb;
  }

  function valor(celda) {
    let v = celda.value;
    if (v && typeof v === 'object') v = v.richText ? v.richText.map(t => t.text).join('') : (v.result ?? v.text ?? null);
    if (typeof v === 'string') v = v.replace(/\u00a0/g, ' ').trim();
    return v === '' || v === undefined ? null : v;
  }
  const texto = c => { const v = valor(c); return v === null ? null : String(v); };

  // Devuelve { datos, errores, avisos }. Con errores no hay que subir nada.
  function leer(wb) {
    const errores = [], avisos = [];
    const hoja = n => wb.getWorksheet(n) || (errores.push(`Falta la hoja "${n}".`), null);
    const [hc, hp, he, hk] = [H.cho, H.prov, H.est, H.cat].map(hoja);
    if (errores.length) return { errores, avisos };

    const pedir = (ws, titulos) => titulos.forEach((t, i) => {
      if (llano(valor(ws.getCell(1, i + 1)) ?? '') !== llano(t)) errores.push(`Hoja "${ws.name}": la columna ${i + 1} tiene que ser "${t}".`);
    });
    pedir(hc, ['Chofer', 'Patente', 'Interno', 'Residencia', 'Uso', 'PIN', 'Activo']);
    pedir(hp, ['Provincia', 'Cantidad de estaciones']);
    pedir(he, ['Código', 'Estación', 'Ciudad', 'Provincia']);
    pedir(hk, ['Código', 'Estación', 'Dirección', 'Ciudad', 'Provincia', 'Latitud', 'Longitud']);
    if (errores.length) return { errores, avisos };

    const estaciones = new Map(), choferes = new Map(), patentes = new Map();
    hk.eachRow((r, f) => {
      if (f === 1) return;
      const [cod, nombre, direccion, ciudad, prov, lat, lon] = [1, 2, 3, 4, 5, 6, 7].map(i => valor(r.getCell(i)));
      if ([cod, nombre, direccion, ciudad, prov, lat, lon].every(v => v === null)) return;
      const donde = `Hoja "${H.cat}", fila ${f}`;
      const codigo = Number(cod), pr = prov && provincia(prov);
      const la = Number(String(lat ?? 'x').replace(',', '.')), lo = Number(String(lon ?? 'x').replace(',', '.'));
      if (cod === null || !Number.isSafeInteger(codigo) || codigo <= 0) return errores.push(`${donde}: el código tiene que ser un número entero.`);
      if (estaciones.has(codigo)) return errores.push(`${donde}: el código ${codigo} está repetido.`);
      if (!nombre) errores.push(`${donde}: falta el nombre de la estación.`);
      if (!pr) errores.push(`${donde}: provincia no reconocida (${prov ?? 'vacía'}).`);
      if (!(la > -56 && la < -21 && lo > -74 && lo < -53)) errores.push(`${donde}: la latitud o la longitud no cae en la Argentina.`);
      estaciones.set(codigo, { codigo, nombre: String(nombre), direccion: direccion && String(direccion), ciudad: ciudad && String(ciudad), provincia: pr, lat: la, lon: lo });
    });

    hc.eachRow((r, f) => {
      if (f === 1) return;
      const [nombre, patente, interno, residencia, uso, pin, activo] = [1, 2, 3, 4, 5, 6, 7].map(i => texto(r.getCell(i)));
      if (![nombre, patente, interno, residencia, uso, pin].some(Boolean)) return;
      const donde = `Hoja "${H.cho}", fila ${f}`;
      if (!nombre) return errores.push(`${donde}: falta el nombre del chofer.`);
      if (choferes.has(llano(nombre))) return errores.push(`${donde}: ${nombre} está repetido.`);
      const clave = llano(patente ?? '').replace(/[^A-Z0-9]/g, '');
      if (!clave) errores.push(`${donde}: a ${nombre} le falta la patente.`);
      else if (patentes.has(clave)) errores.push(`${donde}: la patente ${patente} ya la tiene ${patentes.get(clave)}.`);
      patentes.set(clave, nombre);
      if (pin && !/^\d{6}$/.test(pin)) errores.push(`${donde}: el PIN de ${nombre} tiene que ser de 6 números.`);
      if (activo && !['SI', 'NO'].includes(llano(activo))) errores.push(`${donde}: "Activo" tiene que ser SI o NO.`);
      choferes.set(llano(nombre), { nombre: nombre.normalize('NFC').toUpperCase().replace(/\s+/g, ' '), patente, interno, residencia, uso, pin, activo: llano(activo ?? 'SI') !== 'NO', provincias: [], estaciones: {} });
    });

    const marcas = (ws, desde, clave, aplicar) => {
      const cols = [], vistos = new Set();
      for (let i = desde; i <= ws.columnCount; i++) {
        const t = texto(ws.getCell(1, i));
        if (!t) {
          for (let f = 2; f <= ws.rowCount; f++) if (texto(ws.getCell(f, i))) { errores.push(`Hoja "${ws.name}": la columna ${ws.getColumn(i).letter} tiene marcas pero no dice de qué chofer es.`); break; }
          continue;
        }
        const ch = choferes.get(llano(t));
        if (!ch) errores.push(`Hoja "${ws.name}", columna ${ws.getColumn(i).letter}: ${t} no está en la hoja "${H.cho}".`);
        else if (vistos.has(ch)) errores.push(`Hoja "${ws.name}": ${t} tiene dos columnas.`);
        else { vistos.add(ch); cols.push([i, ch]); }
      }
      const filas = new Set();
      ws.eachRow((r, f) => {
        if (f === 1) return;
        const crudo = valor(r.getCell(1)), k = crudo === null ? null : clave(crudo);
        const conMarca = cols.filter(([i]) => texto(r.getCell(i)));
        if (!k) {
          if (crudo !== null || conMarca.length) errores.push(`Hoja "${ws.name}", fila ${f}: "${crudo ?? 'vacío'}" no existe.`);
          return;
        }
        if (filas.has(k)) return errores.push(`Hoja "${ws.name}", fila ${f}: ${crudo} está repetido.`);
        filas.add(k);
        for (const [i, ch] of conMarca) {
          const v = llano(texto(r.getCell(i)));
          if (v === 'SI' || v === 'X') aplicar(ch, k, true);
          else if (v === 'NO') aplicar(ch, k, false);
          else errores.push(`Hoja "${ws.name}", celda ${r.getCell(i).address}: dice "${v}". Tiene que ser SI, NO o vacío.`);
        }
      });
    };
    marcas(hp, 3, provincia, (ch, pr, v) => { if (v) ch.provincias.push(pr); });
    marcas(he, 5, c => estaciones.has(Number(c)) ? Number(c) : null, (ch, cod, v) => { ch.estaciones[cod] = v; });

    if (!choferes.size) errores.push('No hay ningún chofer cargado.');
    if (!estaciones.size) errores.push('No hay ninguna estación cargada.');
    const datos = { estaciones: [...estaciones.values()], choferes: [...choferes.values()] };
    const resumen = datos.choferes.map(ch => ({
      nombre: ch.nombre, patente: ch.patente, activo: ch.activo, pinNuevo: !!ch.pin,
      cantidad: datos.estaciones.filter(s => ch.estaciones[s.codigo] ?? ch.provincias.includes(s.provincia)).length,
    }));
    const sin = resumen.filter(r => r.activo && !r.cantidad);
    if (sin.length) avisos.push(`${sin.length} choferes activos no tienen ninguna estación habilitada.`);
    return { datos, resumen, errores, avisos };
  }

  const api = { armar, leer, provincia, PROVINCIAS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.Planilla = api;
})(typeof self !== 'undefined' ? self : this);
