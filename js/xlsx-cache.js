/* Lee el Excel en el navegador. La carga vive solo en esta página. */
window.QB = window.QB || {};

(function () {
  const DB_NAME = 'qb-rendimiento';
  const STORE = 'cache';
  const KEY = 'actual';

  function u16(view, off) {
    return view.getUint16(off, true);
  }
  function u32(view, off) {
    return view.getUint32(off, true);
  }

  async function inflateRaw(bytes) {
    if (typeof DecompressionStream !== 'function') {
      throw new Error('Este navegador no puede leer el Excel');
    }
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    const buf = await new Response(stream).arrayBuffer();
    return new Uint8Array(buf);
  }

  function findEocd(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const min = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= min; i--) {
      if (u32(view, i) === 0x06054b50) return i;
    }
    throw new Error('El archivo no es un Excel válido');
  }

  async function unzip(buffer) {
    const bytes = new Uint8Array(buffer);
    const view = new DataView(buffer);
    const eocd = findEocd(bytes);
    const count = u16(view, eocd + 10);
    let offset = u32(view, eocd + 16);
    const files = Object.create(null);
    const decoder = new TextDecoder('utf-8');
    for (let i = 0; i < count; i++) {
      if (u32(view, offset) !== 0x02014b50) throw new Error('Excel dañado');
      const method = u16(view, offset + 10);
      const compSize = u32(view, offset + 20);
      const nameLen = u16(view, offset + 28);
      const extraLen = u16(view, offset + 30);
      const commentLen = u16(view, offset + 32);
      const localOff = u32(view, offset + 42);
      const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLen));
      const localNameLen = u16(view, localOff + 26);
      const localExtraLen = u16(view, localOff + 28);
      const dataStart = localOff + 30 + localNameLen + localExtraLen;
      const packed = bytes.subarray(dataStart, dataStart + compSize);
      let raw;
      if (method === 0) raw = packed;
      else if (method === 8) raw = await inflateRaw(packed);
      else throw new Error('Compresión de Excel no soportada');
      files[name.replace(/\\/g, '/')] = raw;
      offset += 46 + nameLen + extraLen + commentLen;
    }
    return files;
  }

  function xmlText(files, name) {
    const raw = files[name];
    if (!raw) return '';
    return new TextDecoder('utf-8').decode(raw);
  }

  function decodeXml(s) {
    return String(s || '')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');
  }

  function sharedStrings(xml) {
    const out = [];
    if (!xml) return out;
    const items = xml.match(/<si\b[\s\S]*?<\/si>/g) || [];
    items.forEach((si) => {
      const parts = [];
      const re = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
      let m;
      while ((m = re.exec(si))) parts.push(decodeXml(m[1]));
      out.push(parts.join(''));
    });
    return out;
  }

  function colOf(ref) {
    const m = String(ref || '').match(/^([A-Z]+)/);
    return m ? m[1] : '';
  }

  function excelDate(raw) {
    const serial = Number(raw);
    if (Number.isFinite(serial) && serial > 40000) {
      const utc = new Date(Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000);
      const y = utc.getUTCFullYear();
      const mo = String(utc.getUTCMonth() + 1).padStart(2, '0');
      const d = String(utc.getUTCDate()).padStart(2, '0');
      return y + '-' + mo + '-' + d;
    }
    const iso = String(raw || '').match(/(\d{4})-(\d{2})-(\d{2})/);
    if (iso) return iso[0];
    const dmy = String(raw || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (dmy) {
      return dmy[3] + '-' + String(dmy[2]).padStart(2, '0') + '-' + String(dmy[1]).padStart(2, '0');
    }
    return '';
  }

  function fold(s) {
    return String(s || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .trim()
      .toLowerCase()
      .replace(/\s+/g, ' ');
  }

  function rowCells(xml, ss, rowNumber) {
    const out = Object.create(null);
    if (!xml) return out;
    const rows = xml.split('<row');
    for (let i = 1; i < rows.length; i++) {
      const chunk = rows[i];
      const rn = chunk.match(/^\s*r="(\d+)"/);
      if (!rn || Number(rn[1]) !== rowNumber) continue;
      const cells = chunk.match(/<c\b[^>]*(?:\/>|>[\s\S]*?<\/c>)/g) || [];
      cells.forEach((cell) => {
        const attrs = (cell.match(/<c\b([^>]*)>/) || [])[1] || '';
        const ref = (attrs.match(/\br="([^"]+)"/) || [])[1] || '';
        const col = colOf(ref);
        const inner = cell.indexOf('</c>') >= 0 ? cell.slice(cell.indexOf('>') + 1) : '';
        out[col] = cellText(attrs, inner, ss);
      });
      break;
    }
    return out;
  }

  function sheetXmls(files) {
    const ss = sharedStrings(xmlText(files, 'xl/sharedStrings.xml'));
    return sheetTargets(files)
      .map((target) => ({ target: target, xml: xmlText(files, target), ss: ss }))
      .filter((item) => item.xml);
  }

  function isProductionHeader(headers) {
    const huerto = fold(headers.B);
    const variedad = fold(headers.E);
    const apellido = fold(headers.I);
    const nombre = fold(headers.J);
    const fecha = fold(headers.K);
    const dni = fold(headers.G);
    const ci = fold(headers.H);
    return (
      huerto.indexOf('huerto') >= 0 &&
      variedad.indexOf('variedad') >= 0 &&
      apellido.indexOf('apellido') >= 0 &&
      nombre.indexOf('nombre') >= 0 &&
      fecha.indexOf('fecha') >= 0 &&
      (dni.indexOf('dni') >= 0 || ci.indexOf('ci') >= 0 || ci.indexOf('dni') >= 0)
    );
  }

  function assertProductionFormat(files, archivo) {
    const sheets = sheetXmls(files);
    const ok = sheets.some((sheet) => isProductionHeader(rowCells(sheet.xml, sheet.ss, 1)));
    if (!ok) {
      throw new Error(
        (archivo || 'El Excel') +
          ' no tiene el mismo formato. Debe traer Huerto, Variedad, CI, Apellido, Nombre y Fecha.'
      );
    }
  }

  function canonCi(raw) {
    let ci = String(raw || '').replace(/\D/g, '');
    if (ci.length < 7) return '';
    if (ci.length > 9) ci = ci.slice(0, 9);
    if (ci.length >= 7 && ci.length < 8) ci = ci.padStart(8, '0');
    return ci;
  }

  function readDniList(files, archivo) {
    const sheets = sheetXmls(files);
    if (sheets.some((sheet) => isProductionHeader(rowCells(sheet.xml, sheet.ss, 1)))) {
      throw new Error('Ese archivo es de producción. Súbalo en Cargar Excel, no en la lista de DNI.');
    }
    const found = [];
    const seen = Object.create(null);
    sheets.forEach((sheet) => {
      const header = rowCells(sheet.xml, sheet.ss, 1);
      let col = '';
      Object.keys(header).forEach((key) => {
        const name = fold(header[key]);
        if (!col && (name === 'dni' || name === 'ci' || name.indexOf('dni') >= 0 || name === 'documento')) col = key;
      });
      if (!col) col = 'A';
      const rows = sheet.xml.split('<row');
      for (let i = 1; i < rows.length; i++) {
        const chunk = rows[i];
        const rn = chunk.match(/^\s*r="(\d+)"/);
        if (!rn) continue;
        const rowNum = Number(rn[1]);
        if (rowNum < 2 && col) {
          const head = fold(header[col] || header.A);
          if (head.indexOf('dni') >= 0 || head.indexOf('ci') >= 0 || head.indexOf('documento') >= 0) continue;
        }
        const cells = chunk.match(/<c\b[^>]*(?:\/>|>[\s\S]*?<\/c>)/g) || [];
        let raw = '';
        cells.forEach((cell) => {
          const attrs = (cell.match(/<c\b([^>]*)>/) || [])[1] || '';
          const ref = (attrs.match(/\br="([^"]+)"/) || [])[1] || '';
          if (colOf(ref) !== col) return;
          const inner = cell.indexOf('</c>') >= 0 ? cell.slice(cell.indexOf('>') + 1) : '';
          raw = cellText(attrs, inner, sheet.ss);
        });
        const ci = canonCi(raw);
        if (!ci || seen[ci]) continue;
        seen[ci] = 1;
        found.push(ci);
      }
    });
    if (!found.length) {
      throw new Error((archivo || 'El Excel') + ' no trae una columna de DNI o CI.');
    }
    return found;
  }

  function bloqueDe(huerto, variedad) {
    const hist = window.QB && QB.historial;
    if (hist && hist.bloqueDe) return hist.bloqueDe(huerto, variedad);
    const v = String(variedad || '').toLowerCase();
    if (v.indexOf('magic') >= 0) return 'ii';
    if (v.indexOf('sekoya') >= 0) return 'i';
    return '';
  }

  function sheetTargets(files) {
    const wb = xmlText(files, 'xl/workbook.xml');
    const rels = xmlText(files, 'xl/_rels/workbook.xml.rels');
    const sheets = [];
    const re = /<sheet\b[^>]*>/g;
    let m;
    let index = 0;
    while ((m = re.exec(wb))) {
      index += 1;
      const tag = m[0];
      const idm = tag.match(/r:id="([^"]+)"/);
      const id = idm ? idm[1] : '';
      let target = '';
      if (id && rels) {
        const rel = rels.match(new RegExp('Id="' + id + '"[^>]*Target="([^"]+)"')) ||
          rels.match(new RegExp('Target="([^"]+)"[^>]*Id="' + id + '"'));
        if (rel) target = rel[1].replace(/\\/g, '/');
      }
      target = target.replace(/\\/g, '/');
      if (target.indexOf('../') === 0) target = target.slice(3);
      if (target.charAt(0) === '/') target = target.slice(1);
      else if (target && target.indexOf('xl/') !== 0) target = 'xl/' + target;
      if (!target) target = 'xl/worksheets/sheet' + index + '.xml';
      sheets.push(target);
    }
    return sheets;
  }

  function cellText(attrs, inner, ss) {
    let val = '';
    const vm = inner.match(/<v>([^<]*)<\/v>/);
    if (vm) val = vm[1];
    if (/\bt="inlineStr"/.test(attrs) || inner.indexOf('<is>') >= 0) {
      const tm = inner.match(/<t\b[^>]*>([\s\S]*?)<\/t>/);
      return tm ? decodeXml(tm[1]) : '';
    }
    if (/\bt="s"/.test(attrs)) {
      const idx = Number(val);
      return idx >= 0 && idx < ss.length ? ss[idx] : '';
    }
    return decodeXml(val);
  }

  function parseWorkbook(files, archivo) {
    assertProductionFormat(files, archivo);
    const ss = sharedStrings(xmlText(files, 'xl/sharedStrings.xml'));
    const people = Object.create(null);
    const daySet = Object.create(null);
    sheetTargets(files).forEach((target) => {
      const xml = xmlText(files, target);
      if (!xml) return;
      const rows = xml.split('<row');
      for (let i = 1; i < rows.length; i++) {
        const chunk = rows[i];
        const rn = chunk.match(/^\s*r="(\d+)"/);
        if (!rn || Number(rn[1]) < 2) continue;
        let ci = '';
        let fecha = '';
        let grupo = '';
        let ape = '';
        let nom = '';
        let huerto = '';
        let variedad = '';
        const cells = chunk.match(/<c\b[^>]*(?:\/>|>[\s\S]*?<\/c>)/g) || [];
        cells.forEach((cell) => {
          const attrs = (cell.match(/<c\b([^>]*)>/) || [])[1] || '';
          const ref = (attrs.match(/\br="([^"]+)"/) || [])[1] || '';
          const col = colOf(ref);
          const inner = cell.indexOf('</c>') >= 0 ? cell.slice(cell.indexOf('>') + 1) : '';
          const txt = cellText(attrs, inner, ss);
          if (col === 'B' && txt) huerto = txt.trim();
          else if (col === 'E' && txt) variedad = txt.trim();
          else if (col === 'F') grupo = txt;
          else if (col === 'G' && !ci) {
            const d = String(txt).replace(/\D/g, '');
            if (d.length >= 7) ci = d;
          } else if (col === 'H') {
            const d = String(txt).replace(/\D/g, '');
            if (d.length >= 7) ci = d;
          } else if (col === 'I') ape = txt;
          else if (col === 'J') nom = txt;
          else if (col === 'K') fecha = excelDate(txt);
        });
        if (!ci || !fecha) continue;
        if (ci.length > 9) ci = ci.slice(0, 9);
        if (ci.length >= 7 && ci.length < 8) ci = ci.padStart(8, '0');
        daySet[fecha] = 1;
        if (!people[ci]) {
          people[ci] = {
            n: [ape, nom].filter(Boolean).join(' '),
            a: String(ape || '').trim(),
            m: String(nom || '').trim(),
            x: Object.create(null)
          };
        } else if ((!people[ci].n || !people[ci].a) && (ape || nom)) {
          people[ci].n = people[ci].n || [ape, nom].filter(Boolean).join(' ');
          people[ci].a = people[ci].a || String(ape || '').trim();
          people[ci].m = people[ci].m || String(nom || '').trim();
        }
        const lic = String(grupo || '').replace(/^grupo\s+/i, '');
        let bloque = bloqueDe(huerto, variedad);
        if (!people[ci].x[fecha]) {
          people[ci].x[fecha] = [0, lic, '', huerto, variedad, bloque];
        }
        people[ci].x[fecha][0] += 1;
        if (lic) people[ci].x[fecha][1] = lic;
        if (huerto) people[ci].x[fecha][3] = huerto;
        if (variedad) people[ci].x[fecha][4] = variedad;
        if (bloque) people[ci].x[fecha][5] = bloque;
      }
    });
    const dias = Object.keys(daySet).sort();
    if (!dias.length) throw new Error('No leí fechas en ese Excel');
    const packP = Object.create(null);
    Object.keys(people).forEach((dni) => {
      packP[dni] = { n: people[dni].n, a: people[dni].a || '', m: people[dni].m || '', x: people[dni].x };
    });
    return {
      archivo: archivo || 'carga.xlsx',
      desde: dias[0],
      hasta: dias[dias.length - 1],
      dias: dias,
      pack: {
        bloque: 'i',
        semanaActual: 0,
        dias: dias,
        p: packP
      }
    };
  }

  function openDb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE);
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error('No se pudo abrir el caché'));
    });
  }

  async function clearCache() {
    const db = await openDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).delete(KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error || new Error('No se pudo limpiar el caché'));
    });
    db.close();
  }

  function mergeParsed(parts) {
    const people = Object.create(null);
    const daySet = Object.create(null);
    parts.forEach((part) => {
      const pack = (part && part.pack && part.pack.p) || {};
      Object.keys(pack).forEach((dni) => {
        const src = pack[dni] || {};
        if (!people[dni]) {
          people[dni] = { n: src.n || '', a: src.a || '', m: src.m || '', x: Object.create(null) };
        } else {
          if (!people[dni].n && src.n) people[dni].n = src.n;
          if (!people[dni].a && src.a) people[dni].a = src.a;
          if (!people[dni].m && src.m) people[dni].m = src.m;
        }
        Object.keys(src.x || {}).forEach((fecha) => {
          daySet[fecha] = 1;
          const rec = src.x[fecha] || [];
          const prev = people[dni].x[fecha];
          if (!prev) {
            people[dni].x[fecha] = rec.slice();
            return;
          }
          prev[0] = (Number(prev[0]) || 0) + (Number(rec[0]) || 0);
          if (rec[1]) prev[1] = rec[1];
          if (rec[3] && prev[3] && prev[3] !== rec[3] && prev[3].indexOf(rec[3]) < 0) prev[3] = prev[3] + ' / ' + rec[3];
          else if (rec[3]) prev[3] = rec[3];
          if (rec[4] && prev[4] && prev[4] !== rec[4] && prev[4].indexOf(rec[4]) < 0) prev[4] = prev[4] + ' / ' + rec[4];
          else if (rec[4]) prev[4] = rec[4];
          if (rec[5]) prev[5] = rec[5];
        });
      });
    });
    const dias = Object.keys(daySet).sort();
    if (!dias.length) throw new Error('No leí fechas en esos Excel');
    return {
      desde: dias[0],
      hasta: dias[dias.length - 1],
      dias: dias,
      pack: {
        bloque: 'i',
        semanaActual: 0,
        dias: dias,
        p: people
      }
    };
  }

  QB.cargaCache = {
    async fromFile(file) {
      return this.fromFiles([file]);
    },
    async fromFiles(fileList) {
      const filesIn = Array.prototype.slice.call(fileList || []).filter(Boolean);
      if (!filesIn.length) throw new Error('Elija al menos un Excel');
      if (filesIn.length > 3) throw new Error('Puede cargar hasta 3 Excel a la vez');
      const parsed = [];
      for (let i = 0; i < filesIn.length; i++) {
        const file = filesIn[i];
        const name = String(file.name || '');
        if (!/\.(xlsx|xlsm)$/i.test(name)) {
          throw new Error(name + ' no es un Excel .xlsx');
        }
        const buffer = await file.arrayBuffer();
        const book = await unzip(buffer);
        parsed.push(parseWorkbook(book, name));
      }
      const merged = parsed.length === 1 ? parsed[0] : mergeParsed(parsed);
      const nombres = filesIn.map((file) => file.name);
      const record = {
        archivo: nombres.join(' + '),
        archivos: nombres,
        desde: merged.desde,
        hasta: merged.hasta,
        dias: merged.dias,
        pack: merged.pack,
        updated: new Date().toISOString()
      };
      return record;
    },
    async readDnis(file) {
      if (!file) throw new Error('Elija el Excel de DNI');
      const name = String(file.name || '');
      if (!/\.(xlsx|xlsm)$/i.test(name)) throw new Error(name + ' no es un Excel .xlsx');
      const buffer = await file.arrayBuffer();
      const book = await unzip(buffer);
      return { archivo: name, dnis: readDniList(book, name) };
    },
    clear: clearCache
  };
})();
