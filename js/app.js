(() => {
  const $ = (id) => document.getElementById(id);
  const state = {
    bloque: 'all',
    view: 'consulta',
    dni: '',
    localDni: '',
    localReady: true,
    consultaDias: null,
    localDias: null,
    datesView: 'consulta',
    version: 0,
    knownDias: [],
    newDias: [],
    uploading: false,
    versionPoll: true,
    lastPersonStats: null,
    localLastPersonStats: null,
    cargaDias: [],
    versionInfo: null
  };

  const scopes = {
    consulta: {
      hero: 'dniHero',
      num: 'dniHeroNumber',
      name: 'dniHeroName',
      meta: 'dniHeroMeta',
      input: 'dniInput',
      result: 'result',
      empty: 'emptyState',
      dates: 'datesSummary',
      dniKey: 'dni',
      statsKey: 'lastPersonStats',
      diasKey: 'consultaDias',
      emptyName: 'Ingrese un DNI para consultar'
    },
    local: {
      hero: 'localDniHero',
      num: 'localDniHeroNumber',
      name: 'localDniHeroName',
      meta: 'localDniHeroMeta',
      input: 'localDniInput',
      result: 'localResult',
      empty: 'localEmptyState',
      dates: 'localDatesSummary',
      dniKey: 'localDni',
      statsKey: 'localLastPersonStats',
      diasKey: 'localDias',
      emptyName: 'Ingrese un DNI para buscar rápido'
    }
  };

  function scopeOf(name) {
    return scopes[name] || scopes.consulta;
  }

  function diasOf(name) {
    return name === 'local' ? state.localDias : state.consultaDias;
  }

  function setDiasOf(name, value) {
    if (name === 'local') state.localDias = value;
    else state.consultaDias = value;
  }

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

  function fechasDisponibles(name) {
    const hist = H();
    const all = hist ? hist.fechasBloque() : [];
    if (name !== 'local') return all;
    const allow = new Set(state.cargaDias || []);
    if (!allow.size) return [];
    return all.filter((f) => allow.has(f));
  }

  function applyDias(name) {
    const hist = H();
    if (!hist) return;
    if (name === 'local') {
      const available = fechasDisponibles('local');
      if (!available.length) {
        hist.setDiasSel([]);
        return;
      }
      const picked = diasOf('local');
      const sel = picked && picked.length ? picked.filter((f) => available.includes(f)) : available;
      hist.setDiasSel(sel.length ? sel : available);
      return;
    }
    hist.setDiasSel(diasOf(name));
  }

  function H() {
    return window.QB && QB.historial;
  }

  function fmtNum(n) {
    const x = Number(n) || 0;
    return x % 1 === 0 ? String(x) : x.toFixed(1);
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
  }

  function setUploadLoading(on, fileName) {
    const box = $('uploadLoading');
    const text = $('uploadLoadingText');
    const btn = $('excelPickBtn');
    const datesEl = $('excelFileDates');
    const empty = $('localEmptyState');
    if (box) box.hidden = !on;
    if (btn) btn.disabled = !!on;
    if (text) {
      text.textContent = fileName
        ? 'Cargando ' + fileName + '. Si trae varios días, espere a que termine.'
        : 'Leyendo el Excel. Si trae varios días, espere a que termine.';
    }
    if (on && datesEl) datesEl.textContent = 'Cargando...';
    if (empty) {
      if (on) {
        empty.hidden = false;
        empty.innerHTML = '<h2>Cargando...</h2><p>Espere a que termine de leer el Excel. No cierre esta página.</p>';
      } else if (empty.querySelector('h2') && empty.querySelector('h2').textContent === 'Cargando...') {
        empty.innerHTML = '<h2>Busca un DNI</h2><p>El resultado de esta carga aparece aquí.</p>';
      }
    }
    const result = $('localResult');
    if (on && result) result.hidden = true;
  }

  async function loadUltimaCarga() {
    if (pageView() !== 'local') return;
    try {
      const res = await fetch('js/ultima-carga.json?t=' + Date.now(), { cache: 'no-store' });
      if (!res.ok) return;
      const info = await res.json();
      if (info && info.archivo) {
        applyCargaFechas(info, true);
        renderMeta(state.versionInfo || null);
        renderDias();
        refreshView();
      }
    } catch (_) {}
  }

  function setBloque(b) {
    state.bloque = b;
    const hist = H();
    if (hist) hist.bloqueActivo = b;
    document.querySelectorAll('[data-bloque]').forEach((btn) => {
      btn.setAttribute('aria-pressed', btn.getAttribute('data-bloque') === b ? 'true' : 'false');
    });
    renderDias();
    refreshView();
  }

  function renderMeta(ver) {
    const meta = $('metaLine');
    if (!meta) return;
    const hist = H();
    const dias = pageView() === 'local' ? fechasDisponibles('local') : hist ? hist.fechasBloque() : [];
    const last = dias.length && hist ? hist.fmtFecha(dias[dias.length - 1]) : '—';
    const n = dias.length;
    const v = ver && ver.v ? ' · v' + ver.v : '';
    meta.textContent =
      n + ' día' + (n === 1 ? '' : 's') + ' · último ' + last + (ver && ver.semana ? ' · sem ' + ver.semana : '') + v;
    meta.title = meta.textContent;
  }

  function fmtFechaLarga(iso) {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[3] + '/' + m[2] + '/' + m[1];
    return String(iso || '—');
  }

  function datesLabel(name) {
    const hist = H();
    if (!hist) return 'Todas las fechas';
    const all = fechasDisponibles(name);
    const sel = diasOf(name);
    if (!sel || !sel.length || sel.length === all.length) {
      return all.length ? 'Todas las fechas (' + all.length + ')' : 'Sin fechas';
    }
    if (sel.length === 1) return fmtFechaLarga(sel[0]);
    return sel.length + ' fechas seleccionadas';
  }

  function renderDatesSummary() {
    ['consulta', 'local'].forEach((name) => {
      const el = $(scopeOf(name).dates);
      if (el) el.textContent = datesLabel(name);
    });
  }

  function renderDias() {
    const hist = H();
    const wrap = $('datesGrid');
    if (!hist || !wrap) return;
    applyDias(state.datesView);
    const fechas = fechasDisponibles(state.datesView);
    const sel = new Set(hist.diasSel || []);
    const news = new Set(state.newDias || []);
    wrap.innerHTML = fechas.length
      ? fechas
      .map((f) => {
        const on = hist.diasSel == null || sel.has(f);
        const isNew = news.has(f);
        return (
          '<button type="button" class="day-chip' +
          (on ? ' is-on' : '') +
          (isNew ? ' is-new' : '') +
          '" data-dia="' +
          f +
          '" aria-pressed="' +
          (on ? 'true' : 'false') +
          '">' +
          fmtFechaLarga(f) +
          (isNew ? '<span class="day-new">nuevo</span>' : '') +
          '</button>'
        );
      })
      .join('')
      : '<p class="muted">Este Excel no trae fechas para mostrar.</p>';
    renderDatesSummary();
  }

  function toggleDia(iso) {
    const hist = H();
    if (!hist) return;
    applyDias(state.datesView);
    const all = fechasDisponibles(state.datesView);
    let next = (hist.diasSel == null ? all : hist.diasSel).slice();
    if (next.includes(iso)) next = next.filter((f) => f !== iso);
    else next.push(iso);
    if (!next.length || next.length === all.length) setDiasOf(state.datesView, null);
    else setDiasOf(state.datesView, next);
    renderDias();
    refreshView();
  }

  function selectAllDias() {
    setDiasOf(state.datesView, null);
    renderDias();
    refreshView();
  }

  function selectLatest() {
    const hist = H();
    if (!hist) return;
    const all = fechasDisponibles(state.datesView);
    if (!all.length) return;
    setDiasOf(state.datesView, [all[all.length - 1]]);
    renderDias();
    refreshView();
  }

  function openDatesModal(name) {
    const modal = $('datesModal');
    if (!modal) return;
    state.datesView = name === 'local' ? 'local' : 'consulta';
    const kicker = modal.querySelector('.modal-kicker');
    if (kicker) kicker.textContent = state.datesView === 'local' ? 'Excel cargado' : 'Historial';
    renderDias();
    modal.hidden = false;
    document.body.classList.add('modal-open');
  }

  function closeDatesModal() {
    const modal = $('datesModal');
    if (!modal) return;
    modal.hidden = true;
    document.body.classList.remove('modal-open');
  }

  function escapeHtml(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function renderPersonResult(st) {
    const body =
      (st.serie || [])
        .slice()
        .reverse()
        .map((d, i) => {
          const bloq = d.bloque === 'ii' ? 'II' : d.bloque === 'i' ? 'I' : '—';
          return (
            '<tr>' +
            '<td class="num">' +
            (i + 1) +
            '</td>' +
            '<td>' +
            d.label +
            '</td>' +
            '<td class="num">' +
            fmtNum(d.jarras) +
            '</td>' +
            '<td>' +
            escapeHtml(d.lic || '—') +
            '</td>' +
            '<td>Licapa ' +
            bloq +
            '</td>' +
            '<td>' +
            escapeHtml(d.huerto || '—') +
            '</td>' +
            '<td>' +
            escapeHtml(d.variedad || '—') +
            '</td>' +
            '</tr>'
          );
        })
        .join('') ||
      '<tr><td colspan="7" class="empty-row">Sin días en el filtro actual</td></tr>';
    return (
      '<header class="result-head">' +
      '<p class="result-kicker">Informe de rendimiento</p>' +
      '<h2>' +
      escapeHtml(st.nombre) +
      '</h2>' +
      '<p class="result-dni">Documento de identidad: ' +
      st.dni +
      '</p>' +
      '</header>' +
      '<div class="stat-grid" role="group" aria-label="Resumen">' +
      '<div class="stat"><span class="stat-label">Total jarras</span><strong class="stat-value">' +
      fmtNum(st.jarrasTotal) +
      '</strong></div>' +
      '<div class="stat"><span class="stat-label">Días trabajados</span><strong class="stat-value">' +
      st.diasTrabajados +
      '</strong></div>' +
      '<div class="stat"><span class="stat-label">Promedio / día</span><strong class="stat-value">' +
      fmtNum(st.promedio) +
      '</strong></div>' +
      '</div>' +
      '<div class="table-caption-bar"><span>Detalle por día</span><button type="button" class="primary table-export btn-export-excel">Descargar Excel</button></div>' +
      '<div class="table-wrap">' +
      '<table class="data-table">' +
      '<caption class="visually-hidden">Detalle por día</caption>' +
      '<thead><tr>' +
      '<th scope="col">N.º</th>' +
      '<th scope="col">Fecha</th>' +
      '<th scope="col">Jarras</th>' +
      '<th scope="col">LIC</th>' +
      '<th scope="col">Bloque</th>' +
      '<th scope="col">Huerto</th>' +
      '<th scope="col">Variedad</th>' +
      '</tr></thead>' +
      '<tbody>' +
      body +
      '</tbody>' +
      '<tfoot><tr>' +
      '<th scope="row" colspan="2">Totales</th>' +
      '<td class="num">' +
      fmtNum(st.jarrasTotal) +
      '</td>' +
      '<td colspan="4">Promedio ' +
      fmtNum(st.promedio) +
      ' jarras / día · ' +
      st.diasTrabajados +
      ' día(s)</td>' +
      '</tr></tfoot>' +
      '</table></div>'
    );
  }

  function renderDiaResult(st) {
    const body =
      (st.top || [])
        .map((d, i) => {
          const bloq = d.bloque === 'ii' ? 'II' : d.bloque === 'i' ? 'I' : '—';
          return (
            '<tr>' +
            '<td class="num">' +
            (i + 1) +
            '</td>' +
            '<td>' +
            escapeHtml(d.nombre) +
            '</td>' +
            '<td class="num mono">' +
            d.dni +
            '</td>' +
            '<td class="num">' +
            fmtNum(d.jarras) +
            '</td>' +
            '<td>' +
            escapeHtml(d.lic || '—') +
            '</td>' +
            '<td>Licapa ' +
            bloq +
            '</td>' +
            '<td>' +
            escapeHtml(d.variedad || '—') +
            '</td>' +
            '</tr>'
          );
        })
        .join('') ||
      '<tr><td colspan="7" class="empty-row">Nadie cosechó ese día en el bloque</td></tr>';
    return (
      '<header class="result-head">' +
      '<p class="result-kicker">Informe del día ' +
      st.label +
      '</p>' +
      '<h2>Rendimiento colectivo</h2>' +
      '<p class="result-dni">Sin filtro de DNI · bloque activo</p>' +
      '</header>' +
      '<div class="stat-grid" role="group" aria-label="Resumen del día">' +
      '<div class="stat"><span class="stat-label">Total jarras</span><strong class="stat-value">' +
      fmtNum(st.jarrasTotal) +
      '</strong></div>' +
      '<div class="stat"><span class="stat-label">Personas</span><strong class="stat-value">' +
      st.personas +
      '</strong></div>' +
      '<div class="stat"><span class="stat-label">Promedio / persona</span><strong class="stat-value">' +
      fmtNum(st.promedio) +
      '</strong></div>' +
      '</div>' +
      '<div class="table-caption-bar"><span>Ranking del día</span></div>' +
      '<div class="table-wrap">' +
      '<table class="data-table">' +
      '<caption class="visually-hidden">Ranking del día</caption>' +
      '<thead><tr>' +
      '<th scope="col">N.º</th>' +
      '<th scope="col">Nombre</th>' +
      '<th scope="col">DNI</th>' +
      '<th scope="col">Jarras</th>' +
      '<th scope="col">LIC</th>' +
      '<th scope="col">Bloque</th>' +
      '<th scope="col">Variedad</th>' +
      '</tr></thead>' +
      '<tbody>' +
      body +
      '</tbody>' +
      '<tfoot><tr>' +
      '<th scope="row" colspan="3">Totales</th>' +
      '<td class="num">' +
      fmtNum(st.jarrasTotal) +
      '</td>' +
      '<td colspan="3">' +
      st.personas +
      ' persona(s) · promedio ' +
      fmtNum(st.promedio) +
      '</td>' +
      '</tr></tfoot>' +
      '</table></div>'
    );
  }

  function renderDniHero(name, dni, person, stats) {
    const sc = scopeOf(name);
    const hero = $(sc.hero);
    const num = $(sc.num);
    const title = $(sc.name);
    const meta = $(sc.meta);
    if (!hero || !num || !title || !meta) return;
    const digits = String(dni || '').replace(/\D/g, '');
    hero.classList.toggle('is-found', !!(person && stats));
    hero.classList.toggle('is-miss', !!(digits.length >= 7 && !person));
    if (!digits) {
      num.textContent = '— — — — — — — —';
      title.textContent = sc.emptyName;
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
      title.textContent = name === 'local' ? 'No está en el Excel cargado' : 'No está en el historial';
      meta.textContent = 'Sin registros en Licapa I / II';
      return;
    }
    title.textContent = 'Siga escribiendo el DNI';
    meta.textContent = 'Licapa I / II';
  }

  function refreshScope(name) {
    if (name === 'local' && state.uploading) return;
    const hist = H();
    const sc = scopeOf(name);
    const box = $(sc.result);
    const empty = $(sc.empty);
    const input = $(sc.input);
    if (!hist || !box) return;
    applyDias(name);
    const raw = input ? input.value : state[sc.dniKey];
    const dni = hist.canonDni(raw);
    state[sc.dniKey] = dni;
    try {
      sessionStorage.setItem(name === 'local' ? 'qb-local-dni' : 'qb-consulta-dni', input ? input.value : dni);
    } catch (_) {}

    if (dni && dni.length >= 7) {
      const person = hist.get(dni);
      const stats = person ? hist.stats(person) : null;
      if (!person || (name === 'local' && !(stats && stats.diasTrabajados))) {
        state[sc.statsKey] = null;
        renderDniHero(name, dni, null, null);
        box.hidden = false;
        if (empty) empty.hidden = true;
        box.innerHTML =
          '<div class="result-miss">' +
          '<p class="result-kicker">Sin datos</p>' +
          '<h2>' +
          (name === 'local' ? 'No está en el Excel cargado' : 'No está en el historial') +
          '</h2>' +
          '<p class="muted">DNI ' +
          dni +
          (name === 'local'
            ? ' no aparece en las fechas del Excel cargado.'
            : ' no aparece en Licapa I / II cargados.') +
          '</p>' +
          '</div>';
        return;
      }
      if (empty) empty.hidden = true;
      box.hidden = false;
      state[sc.statsKey] = stats;
      renderDniHero(name, dni, person, state[sc.statsKey]);
      box.innerHTML = renderPersonResult(state[sc.statsKey]);
      box.classList.remove('pop');
      void box.offsetWidth;
      box.classList.add('pop');
      return;
    }

    const picked = diasOf(name);
    const fecha = picked && picked.length === 1 ? picked[0] : '';
    if (fecha) {
      renderDniHero(name, dni, null, null);
      if (empty) empty.hidden = true;
      box.hidden = false;
      box.innerHTML = renderDiaResult(hist.statsDia(fecha));
      box.classList.remove('pop');
      void box.offsetWidth;
      box.classList.add('pop');
      return;
    }

    state[sc.statsKey] = null;
    renderDniHero(name, dni, null, null);
    box.hidden = true;
    if (empty) empty.hidden = false;
  }

  function refreshView() {
    refreshScope('consulta');
    refreshScope('local');
    renderDatesSummary();
  }

  function showLocalConsulta() {
    state.localReady = true;
    const block = $('localConsulta');
    if (block) block.hidden = false;
    refreshScope('local');
    renderDatesSummary();
  }

  function xmlEsc(s) {
    return String(s == null ? '' : s)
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

  function zipStore(files) {
    const enc = new TextEncoder();
    const parts = [];
    const central = [];
    let offset = 0;
    files.forEach((f) => {
      const name = enc.encode(f.name);
      const data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
      const crc = crc32(data);
      const local = new Uint8Array(30 + name.length);
      const lv = new DataView(local.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(26, name.length, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, data.length, true);
      local.set(name, 30);
      parts.push(local, data);
      const cen = new Uint8Array(46 + name.length);
      const cv = new DataView(cen.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(10, 0, true);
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

  function sheetXml(rows) {
    const body = rows
      .map((row, r) => {
        const cells = row
          .map((val, c) => {
            const ref = colLetter(c + 1) + (r + 1);
            if (typeof val === 'number' && Number.isFinite(val)) {
              return '<c r="' + ref + '"><v>' + val + '</v></c>';
            }
            return (
              '<c r="' +
              ref +
              '" t="inlineStr"><is><t>' +
              xmlEsc(val == null ? '' : val) +
              '</t></is></c>'
            );
          })
          .join('');
        return '<row r="' + (r + 1) + '">' + cells + '</row>';
      })
      .join('');
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      body +
      '</sheetData></worksheet>'
    );
  }

  function exportDniExcel(which) {
    const st = which === 'local' ? state.localLastPersonStats : state.lastPersonStats;
    if (!st) {
      showToast('Consulte un DNI para descargar');
      return;
    }
    const rows = [
      ['Rendimiento', st.nombre],
      ['DNI', st.dni],
      ['Jarras', Number(st.jarrasTotal) || 0],
      ['Días', Number(st.diasTrabajados) || 0],
      ['Promedio', Number(st.promedio) || 0],
      [],
      ['N.º', 'Fecha', 'Jarras', 'LIC', 'Bloque', 'Huerto', 'Variedad']
    ];
    (st.serie || [])
      .slice()
      .reverse()
      .forEach((d, i) => {
        const bloq = d.bloque === 'ii' ? 'II' : d.bloque === 'i' ? 'I' : '';
        rows.push([
          i + 1,
          d.fecha || d.label,
          Number(d.jarras) || 0,
          d.lic || '',
          bloq ? 'Licapa ' + bloq : '',
          d.huerto || '',
          d.variedad || ''
        ]);
      });
    rows.push(['Totales', '', Number(st.jarrasTotal) || 0]);
    const zip = zipStore([
      {
        name: '[Content_Types].xml',
        data:
          '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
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
          '</Relationships>'
      },
      { name: 'xl/worksheets/sheet1.xml', data: sheetXml(rows) }
    ]);
    const blob = new Blob([zip], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'rendimiento-' + st.dni + '.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  }

  async function loadHistorialScript(v) {
    return new Promise((resolve, reject) => {
      const old = document.getElementById('historialDataScript');
      if (old) old.remove();
      const s = document.createElement('script');
      s.id = 'historialDataScript';
      s.src = 'js/historial-data.js?v=' + encodeURIComponent(v || Date.now());
      s.onload = () => resolve();
      s.onerror = () => reject(new Error('No se pudo cargar historial-data.js'));
      document.body.appendChild(s);
    });
  }

  async function applyVersion(ver, opts) {
    opts = opts || {};
    const hist = H();
    const prev = state.knownDias.slice();
    if (opts.reloadData) {
      await loadHistorialScript(ver.v);
      if (hist) hist.boot();
    }
    const nextDias = (ver && ver.dias) || (hist && hist.dias) || [];
    const prevSet = new Set(prev);
    state.newDias = nextDias.filter((d) => prev.length && !prevSet.has(d));
    state.knownDias = nextDias.slice();
    state.version = ver && ver.v ? ver.v : state.version;
    if (ver) state.versionInfo = ver;
    if (hist && state.newDias.length) {
      ['consulta', 'local'].forEach((name) => {
        const current = diasOf(name);
        if (!current || !current.length) return;
        const extra =
          name === 'local'
            ? state.newDias.filter((d) => (state.cargaDias || []).includes(d))
            : state.newDias;
        if (!extra.length) return;
        setDiasOf(name, Array.from(new Set(current.concat(extra))));
      });
    }
    renderMeta(ver);
    renderDias();
    refreshView();
    if (state.newDias.length) {
      showToast(
        state.newDias.length === 1
          ? 'Nuevo día ' + H().fmtFecha(state.newDias[0])
          : state.newDias.length + ' días nuevos cargados'
      );
    }
  }

  async function pollVersion() {
    if (!state.versionPoll) return;
    try {
      const res = await fetch('js/data-version.json?t=' + Date.now(), { cache: 'no-store' });
      if (res.status === 404) {
        state.versionPoll = false;
        return;
      }
      if (!res.ok) return;
      const ver = await res.json();
      if (!ver || !ver.v) return;
      if (ver.v === state.version) return;
      const first = !state.version;
      await applyVersion(ver, { reloadData: !first });
      if (first) state.version = ver.v;
    } catch (_) {
      state.versionPoll = false;
    }
  }

  function localApi(path) {
    if (location.port === '8790') return path;
    return 'http://127.0.0.1:8790' + path;
  }

  async function reloadHistorialNow() {
    const res = await fetch('js/data-version.json?t=' + Date.now(), { cache: 'no-store' });
    if (!res.ok) return;
    const ver = await res.json();
    if (!ver || !ver.v) return;
    await applyVersion(ver, { reloadData: true });
  }

  async function uploadExcel(file) {
    if (!file || state.uploading) return;
    state.uploading = true;
    renderCargaInfo({ archivo: file.name, desde: '', hasta: '' });
    setUploadLoading(true, file.name);
    try {
      const res = await fetch(localApi('/api/upload'), {
        method: 'POST',
        headers: {
          'Content-Type': 'application/octet-stream',
          'X-File-Name': file.name
        },
        body: file
      });
      const txt = await res.text();
      let data = null;
      try {
        data = JSON.parse(txt);
      } catch (_) {}
      if (!res.ok) {
        throw new Error((data && data.error) || txt || 'Error al subir');
      }
      applyCargaFechas(
        {
          archivo: (data && data.archivo) || file.name,
          desde: data && data.desde,
          hasta: data && data.hasta,
          dias: data && data.dias
        },
        true
      );
      showToast('Excel cargado · busca el DNI en esta página');
      await reloadHistorialNow();
      applyCargaFechas(
        {
          archivo: (data && data.archivo) || file.name,
          desde: data && data.desde,
          hasta: data && data.hasta,
          dias: data && data.dias
        },
        false
      );
      setUploadLoading(false);
      showLocalConsulta();
      const dniAfter = $('localDniInput');
      if (dniAfter) dniAfter.focus();
      setTimeout(async () => {
        await reloadHistorialNow();
        if (state.localReady) refreshScope('local');
      }, 2500);
    } catch (err) {
      setUploadLoading(false);
      const datesEl = $('excelFileDates');
      if (datesEl) datesEl.textContent = 'Desde — hasta —';
      const empty = $('localEmptyState');
      if (empty) {
        empty.innerHTML = '<h2>Busca un DNI</h2><p>El resultado de esta carga aparece aquí.</p>';
      }
      showToast('No se pudo subir. ¿Está corriendo serve.ps1?');
    } finally {
      state.uploading = false;
      setUploadLoading(false);
      const input = $('excelInput');
      if (input) input.value = '';
    }
  }

  function pageView() {
    return document.body.getAttribute('data-page') === 'carga' ? 'local' : 'consulta';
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

  function wireSearch(name, formId, inputId) {
    const form = $(formId);
    const input = $(inputId);
    if (form) {
      form.addEventListener('submit', (e) => {
        e.preventDefault();
        refreshScope(name);
      });
    }
    if (input) {
      input.addEventListener('input', () => {
        const d = String(input.value || '').replace(/\D/g, '');
        if (d.length >= 8 || !d) refreshScope(name);
        else renderDniHero(name, d, null, null);
      });
    }
  }

  function wire() {
    wireSearch('consulta', 'searchForm', 'dniInput');
    wireSearch('local', 'localSearchForm', 'localDniInput');
    document.querySelectorAll('[data-bloque]').forEach((btn) => {
      btn.addEventListener('click', () => setBloque(btn.getAttribute('data-bloque')));
    });
    on('menuBtn', 'click', toggleSidebar);
    on('sidebarBackdrop', 'click', closeSidebar);
    on('datesGrid', 'click', (e) => {
      const btn = e.target.closest('[data-dia]');
      if (!btn) return;
      toggleDia(btn.getAttribute('data-dia'));
    });
    on('btnOpenDates', 'click', () => openDatesModal('consulta'));
    on('localBtnOpenDates', 'click', () => openDatesModal('local'));
    on('btnCloseDates', 'click', closeDatesModal);
    on('datesModalBackdrop', 'click', closeDatesModal);
    on('btnModalAll', 'click', selectAllDias);
    on('btnModalLatest', 'click', selectLatest);
    on('btnApplyDates', 'click', closeDatesModal);
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        closeDatesModal();
        closeSidebar();
      }
    });
    on('result', 'click', (e) => {
      if (e.target.closest('.btn-export-excel')) exportDniExcel('consulta');
    });
    on('localResult', 'click', (e) => {
      if (e.target.closest('.btn-export-excel')) exportDniExcel('local');
    });
    const excelInput = $('excelInput');
    const excelPickBtn = $('excelPickBtn');
    if (excelPickBtn && excelInput) {
      excelPickBtn.addEventListener('click', () => {
        if (!state.uploading) excelInput.click();
      });
    }
    if (excelInput) {
      excelInput.addEventListener('change', () => {
        const f = excelInput.files && excelInput.files[0];
        if (f) {
          renderCargaInfo({ archivo: f.name, desde: '', hasta: '' });
          uploadExcel(f);
        }
      });
    }
  }

  function redirectOldCarga() {
    if (pageView() === 'consulta' && location.hash === '#carga') {
      location.replace('carga.html');
      return true;
    }
    return false;
  }

  async function boot() {
    if (redirectOldCarga()) return;
    window.addEventListener('hashchange', redirectOldCarga);
    state.view = pageView();
    state.datesView = state.view;
    wire();
    const hist = H();
    if (hist) {
      hist.bloqueActivo = 'all';
      hist.boot();
      state.knownDias = (hist.dias || []).slice();
    }
    try {
      const saved = sessionStorage.getItem(pageView() === 'local' ? 'qb-local-dni' : 'qb-consulta-dni');
      const input = $(pageView() === 'local' ? 'localDniInput' : 'dniInput');
      if (saved && input) input.value = saved;
    } catch (_) {}
    setBloque('all');
    renderMeta(null);
    renderDias();
    tickClock();
    setInterval(tickClock, 30000);
    await pollVersion();
    await loadUltimaCarga();
    setInterval(() => {
      if (state.versionPoll) pollVersion();
    }, 8000);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
