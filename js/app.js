(() => {
  const $ = (id) => document.getElementById(id);
  const state = {
    bloque: 'all',
    localDni: '',
    localDias: null,
    uploading: false,
    localLastPersonStats: null,
    cargaDias: [],
    dniLista: [],
    dniArchivo: '',
    paramDnis: [],
    paramNombres: {},
    paramInfo: {},
    usandoParametros: false,
    calMonth: '',
    downloadDia: '',
    searchDia: '',
    loteBusqueda: '',
    lotePagina: 1
  };

  const LOTE_PAGE = 25;

  const localScope = {
    hero: 'localDniHero',
    num: 'localDniHeroNumber',
    name: 'localDniHeroName',
    meta: 'localDniHeroMeta',
    input: 'localDniInput',
    emptyName: 'Ingrese un DNI para buscar rápido'
  };

  function normDias(raw) {
    const list = Array.isArray(raw) ? raw : raw ? [raw] : [];
    const seen = Object.create(null);
    const out = [];
    list.forEach((item) => {
      const f = String(item || '').trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(f) || seen[f]) return;
      seen[f] = 1;
      out.push(f);
    });
    return out.sort();
  }

  function fechasDisponibles() {
    const hist = H();
    const all = hist ? hist.fechasBloque() : [];
    const allow = new Set(state.cargaDias || []);
    if (!allow.size) return [];
    return all.filter((f) => allow.has(f));
  }

  function applyDias() {
    const hist = H();
    if (!hist) return;
    const available = fechasDisponibles();
    if (!available.length) {
      hist.setDiasSel([]);
      return;
    }
    const picked = state.localDias;
    const sel = picked && picked.length ? picked.filter((f) => available.includes(f)) : available;
    hist.setDiasSel(sel.length ? sel : available);
  }

  function H() {
    return window.QB && QB.historial;
  }

  function fmtNum(n) {
    const x = Number(n) || 0;
    return x % 1 === 0 ? String(x) : x.toFixed(1);
  }

  function categoriaDe(promedio) {
    const n = Number(promedio) || 0;
    if (n >= 65) return { code: 'A', label: 'A-MUY BUENO' };
    if (n >= 54) return { code: 'B', label: 'B-BUENO' };
    if (n >= 43) return { code: 'C', label: 'C-REGULAR' };
    if (n >= 32) return { code: 'D', label: 'D-MALO' };
    return { code: 'E', label: 'E-MUY MALO' };
  }

  function renderEscala(promedio) {
    const body = $('escalaBody');
    if (!body) return;
    const cat = promedio == null || promedio === '' ? null : categoriaDe(promedio);
    body.querySelectorAll('tr').forEach((row) => {
      row.classList.toggle('is-on', !!(cat && row.getAttribute('data-cat') === cat.code));
    });
  }

  function showToast(msg) {
    const toast = $('toast');
    if (!toast) return;
    toast.textContent = msg;
    toast.hidden = false;
    toast.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => {
      toast.classList.remove('show');
      toast.hidden = true;
    }, 4200);
  }

  function renderCargaInfo(info) {
    const nameEl = $('excelFileName');
    const datesEl = $('excelFileDates');
    if (!nameEl && !datesEl) return;
    const archivo = info && info.archivo ? String(info.archivo) : '';
    const desde = info && info.desde ? String(info.desde) : '';
    const hasta = info && info.hasta ? String(info.hasta) : '';
    if (nameEl) nameEl.textContent = archivo || 'Ningún archivo';
    if (datesEl) {
      datesEl.textContent =
        'Desde ' + (desde ? fmtFechaLarga(desde) : '—') + ' hasta ' + (hasta ? fmtFechaLarga(hasta) : '—');
    }
    renderCargaResumen();
  }

  function renderCargaResumen() {
    const diasEl = $('cargaResumenDias');
    const personasEl = $('cargaResumenPersonas');
    const bloqueEl = $('cargaResumenBloque');
    const jarrasEl = $('cargaResumenJarras');
    const archivosEl = $('cargaResumenArchivos');
    const formatoEl = $('cargaResumenFormato');
    if (!diasEl && !personasEl && !bloqueEl) return;
    const hist = H();
    const diasCarga = state.cargaDias || [];
    const dias = diasCarga.length;
    let personas = 0;
    let jarras = 0;
    let licapaI = false;
    let licapaII = false;
    if (hist && dias) {
      Object.keys(hist.byDni || {}).forEach((dni) => {
        const diasPersona = (hist.byDni[dni] && hist.byDni[dni].dias) || {};
        let visto = false;
        diasCarga.forEach((fecha) => {
          const raw = diasPersona[fecha];
          const rec = raw && hist.diaEnBloque(raw) ? raw : null;
          if (!rec) return;
          visto = true;
          jarras += Number(rec.jarras) || 0;
          const bloque = hist.bloqueDe(rec.huerto, rec.variedad) || rec.bloque;
          if (bloque === 'i') licapaI = true;
          if (bloque === 'ii') licapaII = true;
        });
        if (visto) personas += 1;
      });
    }
    const nombre = (($('excelFileName') && $('excelFileName').textContent) || '').trim();
    const archivos = !nombre || nombre === 'Ningún archivo' ? 0 : nombre.split(' + ').filter(Boolean).length;
    if (diasEl) diasEl.textContent = dias ? String(dias) : '—';
    if (personasEl) personasEl.textContent = dias ? String(personas) : '—';
    if (bloqueEl) {
      bloqueEl.textContent = licapaI && licapaII ? 'Licapa I y II' : licapaI ? 'Licapa I' : licapaII ? 'Licapa II' : dias ? 'Sin datos' : '—';
    }
    if (jarrasEl) jarrasEl.textContent = dias ? fmtNum(jarras) : '—';
    if (archivosEl) archivosEl.textContent = archivos ? String(archivos) : '—';
    if (formatoEl) formatoEl.textContent = dias ? 'Correcto' : '—';
  }

  function applyCargaFechas(info, resetSel) {
    const desde = info && info.desde ? String(info.desde) : '';
    const hasta = info && info.hasta ? String(info.hasta) : '';
    let dias = normDias(info && info.dias);
    if (!dias.length && desde && hasta) {
      const hist = H();
      const all = hist ? hist.fechasBloque() : [];
      dias = all.filter((f) => f >= desde && f <= hasta);
    }
    state.cargaDias = dias;
    if (resetSel) state.localDias = null;
    renderCargaInfo(info || {});
    renderCalendar();
  }

  function mesesCarga() {
    const months = [];
    const seen = Object.create(null);
    (state.cargaDias || []).forEach((iso) => {
      const key = String(iso || '').slice(0, 7);
      if (!key || seen[key]) return;
      seen[key] = 1;
      months.push(key);
    });
    return months;
  }

  function diaCalendarioElegido() {
    return state.localDias && state.localDias.length === 1 ? state.localDias[0] : '';
  }

  function renderCalendar() {
    const wrap = $('cargaCalendar');
    if (!wrap) return;
    const dias = state.cargaDias || [];
    if (!dias.length) {
      state.calMonth = '';
      wrap.innerHTML = '<p class="muted">Cargue un Excel para pintar los días.</p>';
      return;
    }
    const have = new Set(dias);
    const months = mesesCarga();
    const elegido = diaCalendarioElegido();
    if (months.indexOf(state.calMonth) < 0) {
      state.calMonth = (elegido && elegido.slice(0, 7)) || months[months.length - 1];
    }
    const key = state.calMonth;
    const year = Number(key.slice(0, 4));
    const month = Number(key.slice(5, 7));
    const first = new Date(year, month - 1, 1);
    const start = (first.getDay() + 6) % 7;
    const lastDate = new Date(year, month, 0).getDate();
    const title = first.toLocaleDateString('es-PE', { month: 'long', year: 'numeric' });
    const monthIndex = months.indexOf(key);
    const week = ['L', 'M', 'M', 'J', 'V', 'S', 'D'];
    let cells = '';
    for (let i = 0; i < start; i++) cells += '<span class="cal-day is-pad"></span>';
    for (let day = 1; day <= lastDate; day++) {
      const iso =
        year +
        '-' +
        String(month).padStart(2, '0') +
        '-' +
        String(day).padStart(2, '0');
      const on = have.has(iso);
      const sel = on && elegido === iso;
      cells +=
        '<button type="button" class="cal-day' +
        (on ? ' has-data' : '') +
        (sel ? ' is-selected' : '') +
        '" data-cal-dia="' +
        iso +
        '"' +
        (on ? '' : ' disabled') +
        '>' +
        day +
        '</button>';
    }
    wrap.innerHTML =
      '<div class="cal-nav">' +
      '<button type="button" class="cal-nav-btn" data-cal-move="-1" aria-label="Mes anterior"' +
      (monthIndex <= 0 ? ' disabled' : '') +
      '>‹</button>' +
      '<p class="cal-month-title">' +
      title +
      '</p>' +
      '<button type="button" class="cal-nav-btn" data-cal-move="1" aria-label="Mes siguiente"' +
      (monthIndex >= months.length - 1 ? ' disabled' : '') +
      '>›</button>' +
      '</div>' +
      '<div class="cal-week">' +
      week.map((d) => '<span>' + d + '</span>').join('') +
      '</div>' +
      '<div class="cal-grid">' +
      cells +
      '</div>' +
      '<p class="cal-legend">' +
      dias.length +
      ' día' +
      (dias.length === 1 ? '' : 's') +
      ' con data</p>' +
      '<button type="button" class="cal-download" id="calDownloadBtn">Descargar data de ese día</button>';
  }

  function moverMesCalendario(step) {
    const months = mesesCarga();
    const index = months.indexOf(state.calMonth);
    const next = months[index + step];
    if (!next) return;
    state.calMonth = next;
    renderCalendar();
  }

  function nombreLista(person) {
    if (!person) return '';
    const nom = String(person.nombres || '').trim();
    const ape = String(person.apellidos || '').trim();
    if (nom || ape) return [nom, ape].filter(Boolean).join(' - ');
    return person.nombre || '';
  }

  function dnisDeCarga() {
    const hist = H();
    if (!hist || !hist.byDni) return [];
    if (!(state.cargaDias || []).length) return [];
    applyDias();
    const dias = hist.fechasActivas().slice();
    const out = [];
    Object.keys(hist.byDni).forEach((dni) => {
      const person = hist.byDni[dni];
      const hit = dias.some((fecha) => {
        const raw = person && person.dias && person.dias[fecha];
        return raw && hist.diaEnBloque(raw);
      });
      if (hit) out.push((person && person.dni) || dni);
    });
    return out;
  }

  function listaMasiva() {
    if (state.dniLista.length) return state.dniLista;
    return dnisDeCarga();
  }

  function paramDe(dni) {
    return state.paramInfo[dni] || null;
  }

  function nombreMasivo(person, dni) {
    if (person) return nombreLista(person);
    const info = paramDe(dni);
    return (info && info.nombre) || state.paramNombres[dni] || 'No está en la carga';
  }

  function canonParamDni(raw) {
    let ci = String(raw == null ? '' : raw).replace(/\D/g, '');
    if (ci.length < 7) return '';
    if (ci.length > 8) ci = ci.slice(-8);
    if (ci.length < 8) ci = ci.padStart(8, '0');
    return ci;
  }

  async function asegurarParametros() {
    if (state.paramDnis.length) return state.paramDnis;
    const res = await fetch('parametros_rendimientos_cosecha_2026.json.txt');
    if (!res.ok) throw new Error('No se pudo leer el archivo de parámetros');
    const data = await res.json();
    const hojas = (data && data.hojas) || [];
    const hoja = hojas.find((item) => item && item.nombre === 'PERSONAL');
    const filas = (hoja && hoja.filas) || [];
    const seen = Object.create(null);
    const dnis = [];
    const nombres = {};
    const info = {};
    filas.forEach((row, index) => {
      if (!row || index === 0) return;
      const celdas = row.celdas || {};
      const dni = canonParamDni(celdas.A);
      if (!dni || seen[dni]) return;
      seen[dni] = 1;
      dnis.push(dni);
      const nombre = String(celdas.B || '').trim();
      nombres[dni] = nombre;
      info[dni] = {
        nombre: nombre,
        cargo: String(celdas.C || '').trim(),
        estado: String(celdas.I || '').trim()
      };
    });
    if (!dnis.length) throw new Error('El archivo de parámetros no trae DNI');
    state.paramDnis = dnis;
    state.paramNombres = nombres;
    state.paramInfo = info;
    return dnis;
  }

  async function activarListaMasiva() {
    try {
      await asegurarParametros();
    } catch (_) {}
    if (state.dniLista.length) return state.dniLista;
    state.usandoParametros = false;
    return dnisDeCarga();
  }

  function celdasParametro(dni) {
    const info = paramDe(dni) || {};
    return {
      cargo: info.cargo || '',
      estado: info.estado || ''
    };
  }

  function filasDniLote() {
    const hist = H();
    const lista = listaMasiva();
    if (!hist || !lista.length) return { dias: [], rows: [], faltan: 0 };
    applyDias();
    const dias = hist.fechasActivas().slice().sort();
    const rows = [];
    let faltan = 0;
    dias.forEach((fecha) => {
      lista.forEach((dni) => {
        const person = hist.get(dni);
        const raw = person && person.dias && person.dias[fecha];
        const rec = raw && hist.diaEnBloque(raw) ? raw : null;
        if (!rec) {
          faltan += 1;
          const paramFalta = celdasParametro(dni);
          rows.push({
            fecha: fecha,
            ci: dni,
            nombre: nombreMasivo(person, dni),
            cargo: paramFalta.cargo,
            estado: paramFalta.estado,
            huerto: '',
            variedad: '',
            jarras: 0,
            falta: true
          });
          return;
        }
        const paramOk = celdasParametro(dni);
        rows.push({
          fecha: fecha,
          ci: person.dni || dni,
          nombre: nombreLista(person) || nombreMasivo(person, dni),
          cargo: paramOk.cargo,
          estado: paramOk.estado,
          huerto: rec.huerto || '',
          variedad: rec.variedad || '',
          jarras: Number(rec.jarras) || 0,
          falta: false
        });
      });
    });
    return { dias: dias, rows: rows, faltan: faltan };
  }

  function filaLoteHtml(row) {
    const jarras = Math.max(0, Math.round(Number(row.jarras) || 0));
    return (
      '<tr' +
      (row.falta ? ' class="is-miss"' : '') +
      '>' +
      '<td>' +
      fmtFechaLarga(row.fecha) +
      '</td>' +
      '<td class="mono">' +
      escapeHtml(row.ci) +
      '</td>' +
      '<td>' +
      escapeHtml(row.nombre || '—') +
      '</td>' +
      '<td>' +
      escapeHtml(row.cargo || '—') +
      '</td>' +
      '<td>' +
      escapeHtml(row.estado || '—') +
      '</td>' +
      '<td>' +
      escapeHtml(row.huerto || '—') +
      '</td>' +
      '<td>' +
      escapeHtml(row.variedad || '—') +
      '</td>' +
      '<td class="num">' +
      jarras +
      '</td>' +
      '</tr>'
    );
  }

  function filasLoteFiltradas() {
    const data = filasDniLote();
    const raw = state.loteBusqueda || '';
    const q = foldBusqueda(raw);
    const digits = String(raw).replace(/\D/g, '');
    const rows = data.rows.filter((row) => {
      if (!q) return true;
      const ci = String(row.ci || '');
      const nombre = String(row.nombre || '');
      return (
        foldBusqueda(ci).indexOf(q) >= 0 ||
        foldBusqueda(nombre).indexOf(q) >= 0 ||
        (digits && ci.replace(/\D/g, '').indexOf(digits) >= 0)
      );
    });
    const total = rows.reduce((s, row) => s + Math.max(0, Math.round(Number(row.jarras) || 0)), 0);
    return { data: data, rows: rows, total: total };
  }

  function pintarLote() {
    const body = document.querySelector('#dniLoteResult tbody');
    const foot = document.querySelector('#dniLoteResult tfoot td.num');
    const pager = $('lotePager');
    const empty = $('loteBuscarVacio');
    if (!body) return;
    const pack = filasLoteFiltradas();
    const pages = Math.max(1, Math.ceil(pack.rows.length / LOTE_PAGE) || 1);
    if (state.lotePagina > pages) state.lotePagina = pages;
    if (state.lotePagina < 1) state.lotePagina = 1;
    const start = (state.lotePagina - 1) * LOTE_PAGE;
    const slice = pack.rows.slice(start, start + LOTE_PAGE);
    body.innerHTML = slice.map(filaLoteHtml).join('') || '<tr><td colspan="8" class="empty-row">No hay días para mostrar</td></tr>';
    if (foot) foot.textContent = String(pack.total);
    if (empty) empty.hidden = !state.loteBusqueda || pack.rows.length > 0;
    if (pager) {
      const from = pack.rows.length ? start + 1 : 0;
      const to = start + slice.length;
      pager.innerHTML =
        '<button type="button" class="lote-page-btn" data-lote-page="prev"' +
        (state.lotePagina <= 1 ? ' disabled' : '') +
        '>Anterior</button>' +
        '<span>Página ' +
        state.lotePagina +
        ' de ' +
        pages +
        ' · ' +
        from +
        '-' +
        to +
        ' de ' +
        pack.rows.length +
        '</span>' +
        '<button type="button" class="lote-page-btn" data-lote-page="next"' +
        (state.lotePagina >= pages ? ' disabled' : '') +
        '>Siguiente</button>';
    }
  }

  function renderDniLote() {
    const box = $('dniLoteResult');
    const nameEl = $('dniFileName');
    const lista = listaMasiva();
    if (nameEl) {
      nameEl.textContent = state.dniArchivo || 'Ningún archivo';
    }
    const estado = $('dniCargaEstado');
    const leidosEl = $('dniResumenLeidos');
    const encontradosEl = $('dniResumenEncontrados');
    const sinEl = $('dniResumenSin');
    const jarrasEl = $('dniResumenJarras');
    const diasEl = $('dniResumenDias');
    const pedidoEl = $('dniResumenPedido');
    const totalLista = lista.length;
    const diasCarga = state.cargaDias || [];
    let encontrados = 0;
    let jarrasLista = 0;
    if (totalLista && diasCarga.length) {
      const hist = H();
      lista.forEach((dni) => {
        const person = hist && hist.get(dni);
        let tiene = false;
        diasCarga.forEach((fecha) => {
          const raw = person && person.dias && person.dias[fecha];
          const rec = raw && hist.diaEnBloque(raw) ? raw : null;
          if (!rec) return;
          tiene = true;
          jarrasLista += Number(rec.jarras) || 0;
        });
        if (tiene) encontrados += 1;
      });
    }
    const listo = totalLista && diasCarga.length;
    if (leidosEl) leidosEl.textContent = totalLista ? String(totalLista) : '—';
    if (encontradosEl) encontradosEl.textContent = listo ? String(encontrados) : '—';
    if (sinEl) sinEl.textContent = listo ? String(totalLista - encontrados) : '—';
    if (jarrasEl) jarrasEl.textContent = listo ? fmtNum(jarrasLista) : '—';
    if (diasEl) diasEl.textContent = diasCarga.length ? String(diasCarga.length) : '—';
    if (pedidoEl) pedidoEl.textContent = totalLista ? (state.dniLista.length ? 'Lista DNI' : 'Importado') : '—';
    if (estado) {
      estado.textContent = state.dniLista.length
        ? state.dniLista.length + ' DNI leídos de ' + (state.dniArchivo || 'la lista')
        : totalLista
          ? totalLista + ' personas del Excel de producción'
          : 'Cargue el Excel de producción para ver nombres y jarras.';
    }
    if (!box) return;
    const panel = $('dniLotePanel');
    if (!lista.length) {
      box.hidden = true;
      box.innerHTML = '';
      if (panel) panel.hidden = true;
      return;
    }
    if (panel) panel.hidden = false;
    if (!(state.cargaDias || []).length) {
      box.hidden = false;
      box.innerHTML = '<p class="muted">Primero cargue el Excel de producción. Después vuelva a subir la lista de DNI.</p>';
      return;
    }
    const data = filasDniLote();
    state.lotePagina = 1;
    box.hidden = false;
    box.innerHTML =
      '<div class="table-caption-bar"><span>' +
      lista.length +
      (state.dniLista.length ? ' DNI · ' : ' personas · ') +
      (data.dias.length > 1 ? data.dias.length + ' días en orden' : fmtFechaLarga(data.dias[0] || '')) +
      '</span><div class="lote-tools"><label class="lote-search"><span class="visually-hidden">Buscar CI o nombres</span><input id="loteBuscar" type="search" placeholder="Buscar CI o nombres" autocomplete="off" value="' +
      escapeHtml(state.loteBusqueda || '') +
      '" /></label><button type="button" class="primary table-export btn-export-lote">Descargar Excel</button></div></div>' +
      '<div class="table-wrap"><table class="data-table lote-table"><thead><tr>' +
      '<th scope="col">Fecha</th>' +
      '<th scope="col">CI</th>' +
      '<th scope="col">Nombres - Apellidos</th>' +
      '<th scope="col">Cargo</th>' +
      '<th scope="col">Estado</th>' +
      '<th scope="col">Huerto</th>' +
      '<th scope="col">Variedad</th>' +
      '<th scope="col">Cantidad jarras</th>' +
      '</tr></thead><tbody></tbody><tfoot><tr><th scope="row" colspan="7">Totales</th><td class="num">0</td></tr></tfoot></table></div>' +
      '<div class="lote-pager" id="lotePager"></div>' +
      '<p class="muted" id="loteBuscarVacio" hidden>No hay CI o nombres con esa búsqueda.</p>';
    pintarLote();
  }

  function foldBusqueda(s) {
    return String(s || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .trim();
  }

  function filtrarLote() {
    const input = $('loteBuscar');
    state.loteBusqueda = input ? input.value : state.loteBusqueda || '';
    state.lotePagina = 1;
    pintarLote();
  }

  function setUploadLoading(on, fileName, keepDates) {
    const box = $('uploadLoading');
    const text = $('uploadLoadingText');
    const btn = $('excelPickBtn');
    const dniBtn = $('dniPickBtn');
    const excelClear = $('excelClearBtn');
    const dniClear = $('dniClearBtn');
    const datesEl = $('excelFileDates');
    if (box) box.hidden = !on;
    if (btn) btn.disabled = !!on;
    if (dniBtn) dniBtn.disabled = !!on;
    if (excelClear) excelClear.disabled = !!on;
    if (dniClear) dniClear.disabled = !!on;
    if (text) {
      text.textContent = fileName
        ? 'Cargando ' + fileName + '. Si trae varios días, espere a que termine.'
        : 'Leyendo el Excel. Si trae varios días, espere a que termine.';
    }
    if (on && datesEl && !keepDates) datesEl.textContent = 'Cargando...';
  }

  function setBloque(b) {
    state.bloque = b;
    const hist = H();
    if (hist) hist.bloqueActivo = b;
    document.querySelectorAll('[data-bloque]').forEach((btn) => {
      btn.setAttribute('aria-pressed', btn.getAttribute('data-bloque') === b ? 'true' : 'false');
    });
    renderCalendar();
    renderCargaResumen();
    renderDniLote();
    refreshView();
  }

  function renderMeta() {
    const meta = $('metaLine');
    if (!meta) return;
    const hist = H();
    const dias = fechasDisponibles();
    const last = dias.length && hist ? hist.fmtFecha(dias[dias.length - 1]) : '—';
    const n = dias.length;
    meta.textContent = n + ' día' + (n === 1 ? '' : 's') + ' · último ' + last;
    meta.title = meta.textContent;
  }

  function fmtFechaLarga(iso) {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[3] + '/' + m[2] + '/' + m[1];
    return String(iso || '—');
  }

  function escapeHtml(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function renderDniHero(dni, person, stats) {
    const hero = $(localScope.hero);
    const num = $(localScope.num);
    const title = $(localScope.name);
    const meta = $(localScope.meta);
    if (!hero || !num || !title || !meta) return;
    const digits = String(dni || '').replace(/\D/g, '');
    hero.classList.toggle('is-found', !!(person && stats));
    hero.classList.toggle('is-miss', !!(digits.length >= 7 && !person));
    if (!digits) {
      num.textContent = '— — — — — — — —';
      title.textContent = localScope.emptyName;
      meta.textContent = 'Licapa I / II';
      return;
    }
    num.textContent = digits;
    if (person && stats) {
      title.textContent = stats.nombre || person.nombre || 'Trabajador';
      meta.textContent =
        fmtNum(stats.jarrasTotal) +
        ' jarras · ' +
        stats.diasTrabajados +
        ' día' +
        (stats.diasTrabajados === 1 ? '' : 's') +
        ' · promedio ' +
        fmtNum(stats.promedio);
      return;
    }
    if (digits.length >= 7) {
      title.textContent = 'No está en el Excel cargado';
      meta.textContent = 'Sin registros en Licapa I / II';
      return;
    }
    title.textContent = 'Siga escribiendo el DNI';
    meta.textContent = 'Licapa I / II';
  }

  function refreshScope() {
    if (state.uploading) return;
    const hist = H();
    const input = $(localScope.input);
    if (!hist) return;
    applyDias();
    const raw = input ? input.value : state.localDni;
    const digits = String(raw || '').replace(/\D/g, '');
    if (digits && digits.length !== 8) {
      state.localDni = '';
      state.localLastPersonStats = null;
      renderEscala(null);
      renderDniHero(digits.slice(0, 8), null, null);
      return;
    }
    const dni = digits;
    state.localDni = dni;
    try {
      sessionStorage.removeItem('qb-local-dni');
    } catch (_) {}

    if (dni && dni.length === 8) {
      const person = hist.get(dni);
      const stats = person ? hist.stats(person) : null;
      if (!person || !(stats && stats.diasTrabajados)) {
        state.localLastPersonStats = null;
        renderEscala(null);
        renderDniHero(dni, null, null);
        return;
      }
      state.localLastPersonStats = stats;
      renderEscala(stats.promedio);
      renderDniHero(dni, person, stats);
      return;
    }

    state.localLastPersonStats = null;
    renderEscala(null);
    renderDniHero(dni, null, null);
  }

  function refreshView() {
    refreshScope();
  }

  function showLocalConsulta() {
    refreshScope();
  }

  function xmlEsc(s) {
    return String(s == null ? '' : s)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function crc32(buf) {
    let c = ~0;
    for (let i = 0; i < buf.length; i++) {
      c ^= buf[i];
      for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
    return ~c >>> 0;
  }

  function dosStamp() {
    const d = new Date();
    const year = Math.max(1980, d.getFullYear());
    return {
      time: (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2),
      date: ((year - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate()
    };
  }

  function zipStore(files) {
    const enc = new TextEncoder();
    const parts = [];
    const central = [];
    const stamp = dosStamp();
    let offset = 0;
    files.forEach((f) => {
      const name = enc.encode(f.name);
      const data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
      const crc = crc32(data);
      const local = new Uint8Array(30 + name.length);
      const lv = new DataView(local.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, stamp.time, true);
      lv.setUint16(12, stamp.date, true);
      lv.setUint16(26, name.length, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, data.length, true);
      local.set(name, 30);
      parts.push(local, data);
      const cen = new Uint8Array(46 + name.length);
      const cv = new DataView(cen.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, stamp.time, true);
      cv.setUint16(14, stamp.date, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, data.length, true);
      cv.setUint16(28, name.length, true);
      cv.setUint32(42, offset, true);
      cen.set(name, 46);
      central.push(cen);
      offset += local.length + data.length;
    });
    const cenSize = central.reduce((s, b) => s + b.length, 0);
    const end = new Uint8Array(22);
    const ev = new DataView(end.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cenSize, true);
    ev.setUint32(16, offset, true);
    const out = new Uint8Array(offset + cenSize + 22);
    let p = 0;
    parts.forEach((b) => {
      out.set(b, p);
      p += b.length;
    });
    central.forEach((b) => {
      out.set(b, p);
      p += b.length;
    });
    out.set(end, p);
    return out;
  }

  function colLetter(n) {
    let s = '';
    let x = n;
    while (x > 0) {
      const m = (x - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      x = Math.floor((x - 1) / 26);
    }
    return s;
  }

  function sheetXml(rows, formal) {
    const body = rows
      .map((row, r) => {
        const cells = row
          .map((val, c) => {
            const ref = colLetter(c + 1) + (r + 1);
            const style = formal ? (r === 0 ? ' s="1"' : typeof val === 'number' ? ' s="3"' : ' s="2"') : '';
            if (typeof val === 'number' && Number.isFinite(val)) {
              return '<c r="' + ref + '"' + style + '><v>' + val + '</v></c>';
            }
            return (
              '<c r="' +
              ref +
              '"' +
              style +
              ' t="inlineStr"><is><t>' +
              xmlEsc(val == null ? '' : val) +
              '</t></is></c>'
            );
          })
          .join('');
        return '<row r="' + (r + 1) + '">' + cells + '</row>';
      })
      .join('');
    const cols = formal
      ? '<cols><col min="1" max="1" width="14" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/><col min="3" max="3" width="36" customWidth="1"/><col min="4" max="4" width="22" customWidth="1"/><col min="5" max="5" width="18" customWidth="1"/><col min="6" max="6" width="16" customWidth="1"/><col min="7" max="7" width="16" customWidth="1"/><col min="8" max="8" width="16" customWidth="1"/></cols>'
      : '';
    const lastCol = colLetter(Math.max(1, (rows[0] || []).length));
    const lastRow = Math.max(1, rows.length);
    const filter = formal ? '<autoFilter ref="A1:' + lastCol + lastRow + '"/>' : '';
    const freeze = formal
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : '';
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      freeze +
      cols +
      '<sheetData>' +
      body +
      '</sheetData>' +
      filter +
      '</worksheet>'
    );
  }

  function stylesXml() {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="3">' +
      '<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
      '</fonts>' +
      '<fills count="3">' +
      '<fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF2F8A3E"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="2">' +
      '<border><left/><right/><top/><bottom/><diagonal/></border>' +
      '<border><left style="thin"><color rgb="FFD5E0D8"/></left><right style="thin"><color rgb="FFD5E0D8"/></right><top style="thin"><color rgb="FFD5E0D8"/></top><bottom style="thin"><color rgb="FFD5E0D8"/></bottom><diagonal/></border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="4">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="1" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '</cellXfs>' +
      '</styleSheet>'
    );
  }

  function downloadWorkbook(rows, filename) {
    const zip = zipStore([
      {
        name: '[Content_Types].xml',
        data:
          '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
          '</Types>'
      },
      {
        name: '_rels/.rels',
        data:
          '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
          '</Relationships>'
      },
      {
        name: 'xl/workbook.xml',
        data:
          '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          '<sheets><sheet name="Rendimiento" sheetId="1" r:id="rId1"/></sheets></workbook>'
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        data:
          '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
          '</Relationships>'
      },
      { name: 'xl/styles.xml', data: stylesXml() },
      { name: 'xl/worksheets/sheet1.xml', data: sheetXml(rows, true) }
    ]);
    const blob = new Blob([zip], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  }

  function filasDiaMasivo(iso) {
    const hist = H();
    const rows = [];
    if (!hist) return rows;
    listaMasiva().forEach((dni) => {
      const person = hist.get(dni);
      const raw = person && person.dias && person.dias[iso];
      const rec = raw && hist.diaEnBloque(raw) ? raw : null;
      const param = celdasParametro(dni);
      rows.push({
        ci: (person && person.dni) || dni,
        nombre: nombreMasivo(person, dni),
        cargo: param.cargo,
        estado: param.estado,
        huerto: rec ? rec.huerto || '' : '',
        variedad: rec ? rec.variedad || '' : '',
        jarras: rec ? Number(rec.jarras) || 0 : 0
      });
    });
    return rows;
  }

  function closeDownloadDia() {
    const modal = $('downloadDiaModal');
    if (modal) modal.hidden = true;
    state.downloadDia = '';
    if ($('searchDiaModal') && $('searchDiaModal').hidden) {
      document.body.classList.remove('modal-open');
    }
  }

  function openDownloadDia() {
    const iso = diaCalendarioElegido();
    if (!iso) {
      showToast('Seleccione un día en el calendario');
      return;
    }
    state.downloadDia = iso;
    const text = $('downloadDiaText');
    if (text) {
      text.textContent =
        'El ' + fmtFechaLarga(iso) + '. ¿Quiere descargar los DNI masivos o el DNI directo?';
    }
    const modal = $('downloadDiaModal');
    if (modal) modal.hidden = false;
    document.body.classList.add('modal-open');
  }

  async function exportDiaMasivo() {
    const iso = state.downloadDia;
    closeDownloadDia();
    if (!iso) return;
    try {
      await activarListaMasiva();
    } catch (err) {
      showToast((err && err.message) || 'No se pudo leer el archivo de parámetros');
      return;
    }
    renderDniLote();
    const rows = [['Fecha', 'CI', 'Nombres - Apellidos', 'Cargo', 'Estado', 'Huerto', 'Variedad', 'Cantidad jarras']];
    filasDiaMasivo(iso).forEach((row) => {
      rows.push([fmtFechaLarga(iso), row.ci, row.nombre || '', row.cargo || '', row.estado || '', row.huerto || '', row.variedad || '', row.jarras]);
    });
    downloadWorkbook(rows, 'rendimiento-dni-' + iso + '.xlsx');
  }

  function exportDiaDirecto() {
    const iso = state.downloadDia;
    closeDownloadDia();
    if (!iso) return;
    const input = $('localDniInput');
    const dni = String((input && input.value) || '').replace(/\D/g, '');
    if (dni.length !== 8) {
      showToast('Ingrese un DNI de 8 dígitos');
      if (input) input.focus();
      return;
    }
    const hist = H();
    const person = hist ? hist.get(dni) : null;
    const raw = person && person.dias && person.dias[iso];
    const rec = raw && hist.diaEnBloque(raw) ? raw : null;
    if (!person || !rec) {
      showToast('Ese DNI no tiene data ese día');
      return;
    }
    downloadWorkbook(
      [
        ['Fecha', 'CI', 'Nombres - Apellidos', 'Cargo', 'Estado', 'Huerto', 'Variedad', 'Cantidad jarras'],
          [
            fmtFechaLarga(iso),
            person.dni || dni,
            nombreLista(person),
            (celdasParametro(dni).cargo || ''),
            (celdasParametro(dni).estado || ''),
            rec.huerto || '',
            rec.variedad || '',
            Number(rec.jarras) || 0
          ]
      ],
      'rendimiento-' + dni + '-' + iso + '.xlsx'
    );
  }

  function diaParaConsulta() {
    const elegido = diaCalendarioElegido();
    if (elegido) return elegido;
    const dias = state.cargaDias || [];
    return dias.length === 1 ? dias[0] : '';
  }

  function closeSearchDia() {
    const modal = $('searchDiaModal');
    if (modal) modal.hidden = true;
    state.searchDia = '';
    if ($('downloadDiaModal') && $('downloadDiaModal').hidden) {
      document.body.classList.remove('modal-open');
    }
  }

  function openSearchDia() {
    const iso = diaParaConsulta();
    if (!iso) {
      showToast('Seleccione un día en el calendario');
      return;
    }
    if (!(state.cargaDias || []).includes(iso)) return;
    if (!diaCalendarioElegido()) {
      state.localDias = [iso];
      renderCalendar();
      renderDniLote();
      refreshView();
    }
    state.searchDia = iso;
    const text = $('searchDiaText');
    if (text) {
      text.textContent =
        'El ' + fmtFechaLarga(iso) + '. ¿Quiere buscar los DNI masivos o el DNI único?';
    }
    const modal = $('searchDiaModal');
    if (modal) modal.hidden = false;
    document.body.classList.add('modal-open');
  }

  async function buscarDiaMasivo() {
    const iso = state.searchDia;
    closeSearchDia();
    if (!iso) return;
    try {
      await activarListaMasiva();
    } catch (err) {
      showToast((err && err.message) || 'No se pudo armar la lista');
      return;
    }
    if (!listaMasiva().length) {
      showToast('Cargue el Excel de producción');
      return;
    }
    state.localDias = [iso];
    renderCalendar();
    renderDniLote();
    refreshView();
    const panel = $('dniLotePanel');
    if (panel) panel.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function buscarDiaUnico() {
    const iso = state.searchDia;
    closeSearchDia();
    if (!iso) return;
    const input = $('localDniInput');
    const dni = String((input && input.value) || '').replace(/\D/g, '');
    if (dni.length !== 8) {
      showToast('Ingrese un DNI de 8 dígitos');
      if (input) input.focus();
      return;
    }
    state.localDias = [iso];
    renderCalendar();
    renderDniLote();
    refreshView();
    const hero = $('localDniHero');
    if (hero) hero.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }

  function exportDniLote() {
    if (!listaMasiva().length) {
      showToast('No hay DNI para descargar');
      return;
    }
    const data = filasDniLote();
    const rows = [['Fecha', 'CI', 'Nombres - Apellidos', 'Cargo', 'Estado', 'Huerto', 'Variedad', 'Cantidad jarras']];
    data.rows.forEach((row) => {
      rows.push([
        fmtFechaLarga(row.fecha),
        row.ci,
        row.nombre || '',
        row.cargo || '',
        row.estado || '',
        row.huerto || '',
        row.variedad || '',
        Math.max(0, Math.round(Number(row.jarras) || 0))
      ]);
    });
    downloadWorkbook(rows, 'rendimiento-dni.xlsx');
  }

  async function uploadDniExcel(file) {
    if (!file || state.uploading) return;
    state.uploading = true;
    setUploadLoading(true, file.name, true);
    try {
      if (!QB.cargaCache || !QB.cargaCache.readDnis) throw new Error('No está listo el lector de Excel');
      const parsed = await QB.cargaCache.readDnis(file);
      state.dniLista = parsed.dnis || [];
      state.dniArchivo = parsed.archivo || file.name;
      state.usandoParametros = false;
      renderDniLote();
      showToast(state.dniLista.length + ' DNI leídos');
    } catch (err) {
      showToast((err && err.message) || 'No se pudo leer el Excel de DNI');
    } finally {
      state.uploading = false;
      setUploadLoading(false);
      const input = $('dniExcelInput');
      if (input) input.value = '';
    }
  }

  function pickCalendarDay(iso) {
    if (!(state.cargaDias || []).includes(iso)) return;
    if (state.localDias && state.localDias.length === 1 && state.localDias[0] === iso) state.localDias = null;
    else state.localDias = [iso];
    renderCalendar();
    renderDniLote();
    refreshView();
  }

  async function clearProduccionCache() {
    if (state.uploading) return;
    try {
      if (QB.cargaCache && QB.cargaCache.clear) await QB.cargaCache.clear();
    } catch (_) {}
    QB.historialData = null;
    const hist = H();
    if (hist) hist.boot();
    state.cargaDias = [];
    state.localDias = null;
    state.calMonth = '';
    closeDownloadDia();
    state.localLastPersonStats = null;
    state.localDni = '';
    const excelInput = $('excelInput');
    if (excelInput) excelInput.value = '';
    const dniField = $('localDniInput');
    if (dniField) dniField.value = '';
    renderCargaInfo({});
    renderEscala(null);
    renderCalendar();
    renderMeta();
    renderDniLote();
    refreshView();
    showToast('Excel quitado');
  }

  function clearDniCache() {
    if (state.uploading) return;
    state.dniLista = [];
    state.dniArchivo = '';
    state.usandoParametros = false;
    state.lotePagina = 1;
    const input = $('dniExcelInput');
    if (input) input.value = '';
    renderDniLote();
    showToast('Lista de DNI quitada');
  }

  function applyCacheRecord(record, resetSel) {
    if (!record || !record.pack) return;
    QB.historialData = record.pack;
    const hist = H();
    if (hist) hist.boot();
    applyCargaFechas(
      {
        archivo: record.archivo,
        desde: record.desde,
        hasta: record.hasta,
        dias: record.dias
      },
      resetSel
    );
  }

  async function olvidarCargaGuardada() {
    if (!QB.cargaCache || !QB.cargaCache.clear) return;
    try {
      await QB.cargaCache.clear();
    } catch (_) {}
  }

  async function uploadExcel(fileList) {
    const files = Array.prototype.slice.call(fileList || []).filter(Boolean);
    if (!files.length || state.uploading) return;
    if (files.length > 3) {
      showToast('Puede cargar hasta 3 Excel a la vez');
      return;
    }
    state.uploading = true;
    const label = files.map((file) => file.name).join(' + ');
    renderCargaInfo({ archivo: label, desde: '', hasta: '' });
    setUploadLoading(true, label);
    try {
      if (!QB.cargaCache) throw new Error('No está listo el lector de Excel');
      const record = await QB.cargaCache.fromFiles(files);
      applyCacheRecord(record, true);
      showToast(files.length > 1 ? files.length + ' Excel cargados · busca el DNI en esta página' : 'Excel cargado · busca el DNI en esta página');
      setUploadLoading(false);
      showLocalConsulta();
      renderMeta();
      renderCalendar();
      renderDniLote();
      const dniAfter = $('localDniInput');
      if (dniAfter) dniAfter.focus();
    } catch (err) {
      setUploadLoading(false);
      showToast((err && err.message) || 'No se pudo leer el Excel');
      const datesEl = $('excelFileDates');
      if (datesEl && !(state.cargaDias || []).length) datesEl.textContent = 'Desde — hasta —';
    } finally {
      state.uploading = false;
      setUploadLoading(false);
      const input = $('excelInput');
      if (input) input.value = '';
    }
  }

  function on(id, event, fn) {
    const el = $(id);
    if (el) el.addEventListener(event, fn);
  }

  function tickClock() {
    const el = $('sidebarClock');
    if (!el) return;
    const now = new Date();
    el.textContent = now.toLocaleString('es-PE', {
      weekday: 'short',
      day: '2-digit',
      month: 'short',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit'
    });
  }

  function openSidebar() {
    document.body.classList.add('sidebar-open');
    const bd = $('sidebarBackdrop');
    if (bd) bd.hidden = false;
    const menuBtn = $('menuBtn');
    if (menuBtn) menuBtn.setAttribute('aria-expanded', 'true');
  }

  function closeSidebar() {
    document.body.classList.remove('sidebar-open');
    const bd = $('sidebarBackdrop');
    if (bd) bd.hidden = true;
    const menuBtn = $('menuBtn');
    if (menuBtn) menuBtn.setAttribute('aria-expanded', 'false');
  }

  function toggleSidebar() {
    if (document.body.classList.contains('sidebar-open')) closeSidebar();
    else openSidebar();
  }

  function wireSearch() {
    const form = $('localSearchForm');
    const input = $('localDniInput');
    if (form) {
      form.addEventListener('submit', (e) => {
        e.preventDefault();
        refreshScope();
      });
    }
    if (input) {
      input.addEventListener('input', () => {
        let d = String(input.value || '').replace(/\D/g, '').slice(0, 8);
        if (input.value !== d) input.value = d;
        if (d.length === 8 || !d) refreshScope();
        else renderDniHero(d, null, null);
      });
    }
  }

  function wire() {
    wireSearch();
    document.querySelectorAll('[data-bloque]').forEach((btn) => {
      btn.addEventListener('click', () => {
        setBloque(btn.getAttribute('data-bloque'));
        if (window.matchMedia('(max-width: 860px)').matches) closeSidebar();
      });
    });
    on('menuBtn', 'click', toggleSidebar);
    on('sidebarBackdrop', 'click', closeSidebar);
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        closeDownloadDia();
        closeSearchDia();
        closeSidebar();
      }
    });
    on('dniLoteResult', 'click', (e) => {
      if (e.target.closest('.btn-export-lote')) exportDniLote();
      const pageBtn = e.target.closest('[data-lote-page]');
      if (!pageBtn || pageBtn.disabled) return;
      if (pageBtn.getAttribute('data-lote-page') === 'prev') state.lotePagina -= 1;
      else state.lotePagina += 1;
      pintarLote();
    });
    on('dniLoteResult', 'input', (e) => {
      if (e.target && e.target.id === 'loteBuscar') filtrarLote();
    });
    on('cargaCalendar', 'click', (e) => {
      const move = e.target.closest('[data-cal-move]');
      if (move && !move.disabled) {
        moverMesCalendario(Number(move.getAttribute('data-cal-move')) || 0);
        return;
      }
      if (e.target.closest('#calDownloadBtn')) {
        openDownloadDia();
        return;
      }
      const btn = e.target.closest('[data-cal-dia]');
      if (!btn || btn.disabled) return;
      pickCalendarDay(btn.getAttribute('data-cal-dia'));
    });
    on('btnCloseDownloadDia', 'click', closeDownloadDia);
    on('downloadDiaBackdrop', 'click', closeDownloadDia);
    on('btnDownloadMasivo', 'click', exportDiaMasivo);
    on('btnDownloadDirecto', 'click', exportDiaDirecto);
    on('calSearchBtn', 'click', openSearchDia);
    on('btnCloseSearchDia', 'click', closeSearchDia);
    on('searchDiaBackdrop', 'click', closeSearchDia);
    on('btnSearchMasivo', 'click', buscarDiaMasivo);
    on('btnSearchUnico', 'click', buscarDiaUnico);
    const excelInput = $('excelInput');
    const excelPickBtn = $('excelPickBtn');
    if (excelPickBtn && excelInput) {
      excelPickBtn.addEventListener('click', () => {
        if (!state.uploading) excelInput.click();
      });
    }
    if (excelInput) {
      excelInput.addEventListener('change', () => {
        const files = excelInput.files ? Array.prototype.slice.call(excelInput.files) : [];
        if (files.length) {
          renderCargaInfo({ archivo: files.map((file) => file.name).join(' + '), desde: '', hasta: '' });
          uploadExcel(files);
        }
      });
    }
    const dniInput = $('dniExcelInput');
    const dniPickBtn = $('dniPickBtn');
    if (dniPickBtn && dniInput) {
      dniPickBtn.addEventListener('click', () => {
        if (!state.uploading) dniInput.click();
      });
    }
    if (dniInput) {
      dniInput.addEventListener('change', () => {
        const file = dniInput.files && dniInput.files[0];
        if (file) uploadDniExcel(file);
      });
    }
    on('excelClearBtn', 'click', () => {
      clearProduccionCache();
    });
    on('dniClearBtn', 'click', clearDniCache);
  }

  async function boot() {
    wire();
    const hist = H();
    if (hist) {
      hist.bloqueActivo = 'all';
      hist.boot();
    }
    try {
      sessionStorage.removeItem('qb-local-dni');
    } catch (_) {}
    const dniInput = $('localDniInput');
    if (dniInput) dniInput.value = '';
    setBloque('all');
    renderMeta();
    tickClock();
    setInterval(tickClock, 30000);
    await olvidarCargaGuardada();
    try {
      await asegurarParametros();
      renderDniLote();
    } catch (err) {
      showToast((err && err.message) || 'No se pudo leer el archivo de parámetros');
    }
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
