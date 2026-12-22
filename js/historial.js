/* Historial Licapa I / II · snapshot de historial-in */
window.QB = window.QB || {};

QB.historial = {
  anio: 2026,
  semanaActual: 0,
  dias: [],
  diasSel: null,
  bloqueActivo: 'all',
  byDni: Object.create(null),

  normDni(s) {
    return String(s || '').replace(/\D/g, '');
  },

  canonDni(s) {
    let d = this.normDni(s);
    if (!d) return '';
    if (d.length < 8) d = d.padStart(8, '0');
    return d.slice(0, 9);
  },

  nombreLimpio(nombre, dni) {
    const n = String(nombre || '').trim();
    const d = this.normDni(dni);
    if (!n || /^S\/N\b/i.test(n) || n.charAt(0) === '(' || this.normDni(n) === d) {
      return d || '—';
    }
    return n;
  },

  isoWeek(iso) {
    const d = new Date(String(iso) + 'T12:00:00');
    if (Number.isNaN(d.getTime())) return 0;
    d.setHours(0, 0, 0, 0);
    d.setDate(d.getDate() + 3 - ((d.getDay() + 6) % 7));
    const week1 = new Date(d.getFullYear(), 0, 4);
    return (
      1 +
      Math.round(((d.getTime() - week1.getTime()) / 86400000 - 3 + ((week1.getDay() + 6) % 7)) / 7)
    );
  },

  isoWeekYear(iso) {
    const d = new Date(String(iso) + 'T12:00:00');
    d.setDate(d.getDate() + 3 - ((d.getDay() + 6) % 7));
    return d.getFullYear();
  },

  fmtFecha(iso) {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[3] + '/' + m[2];
    return String(iso || '—');
  },

  bloqueDe(huerto, variedad) {
    const h = String(huerto || '').trim().toLowerCase();
    const v = String(variedad || '').trim().toLowerCase();
    const iii = /licapa\s*(iii|3)\b/.test(h);
    const ii = /licapa\s*(ii|2)\b/.test(h);
    const uno = h === 'licapa' || /licapa\s*(i|1)\b/.test(h);
    const sekoya = v.indexOf('sekoya') >= 0;
    const magica = v.indexOf('magic') >= 0;
    if (ii && !iii) return 'ii';
    if (iii) return magica ? 'ii' : 'i';
    if (uno) return magica && !sekoya ? 'ii' : 'i';
    if (sekoya) return 'i';
    if (magica) return 'ii';
    return '';
  },

  diaEnBloque(rec) {
    const want = this.bloqueActivo;
    if (!want || want === 'all') return true;
    const guessed = this.bloqueDe(rec && rec.huerto, rec && rec.variedad);
    if (guessed) return guessed === want;
    const explicit = rec && rec.bloque;
    if (explicit === 'i' || explicit === 'ii') return explicit === want;
    return true;
  },

  fechasBloque() {
    const set = Object.create(null);
    Object.keys(this.byDni || {}).forEach((dni) => {
      const dias = (this.byDni[dni] && this.byDni[dni].dias) || {};
      Object.keys(dias).forEach((f) => {
        if (this.diaEnBloque(dias[f])) set[f] = 1;
      });
    });
    const fechas = Object.keys(set).sort();
    if (fechas.length) return fechas;
    return (this.dias || []).slice();
  },

  setDiasSel(isos) {
    if (isos == null) {
      this.diasSel = null;
      return;
    }
    if (!isos.length) {
      this.diasSel = [];
      return;
    }
    const set = Object.create(null);
    this.fechasBloque().forEach((f) => {
      set[f] = 1;
    });
    const out = [];
    const seen = Object.create(null);
    (isos || []).forEach((raw) => {
      const f = String(raw || '').trim();
      if (!set[f] || seen[f]) return;
      seen[f] = 1;
      out.push(f);
    });
    this.diasSel = out.sort();
  },

  fechasActivas() {
    if (this.diasSel == null) return this.fechasBloque();
    return this.diasSel.slice();
  },

  boot() {
    const pack = window.QB && QB.historialData;
    this.byDni = Object.create(null);
    this.dias = [];
    this.diasSel = null;
    if (!pack || !pack.p) return;
    this.dias = Array.isArray(pack.dias) ? pack.dias.slice() : [];
    this.semanaActual = pack.semanaActual || 0;
    const by = Object.create(null);
    Object.keys(pack.p).forEach((dni) => {
      const src = pack.p[dni] || {};
      const key = this.canonDni(dni) || this.normDni(dni) || dni;
      const dias = (by[key] && by[key].dias) || Object.create(null);
      Object.keys(src.x || {}).forEach((f) => {
        const rec = src.x[f] || [];
        if (dias[f] && dias[f].jarras > 0 && !(Number(rec[0]) > 0)) return;
        dias[f] = {
          jarras: Number(rec[0]) || 0,
          lic: rec[1] || '',
          jefe: rec[2] || '',
          huerto: rec[3] || '',
          variedad: rec[4] || '',
          bloque: rec[5] || ''
        };
      });
      by[key] = {
        dni: key,
        nombre: this.nombreLimpio(src.n, key) || (by[key] && by[key].nombre) || key,
        dias: dias
      };
    });
    this.byDni = by;
  },

  get(dni) {
    const key = this.canonDni(dni) || this.normDni(dni);
    if (!key) return null;
    if (this.byDni[key]) return this.byDni[key];
    const bare = key.replace(/^0+/, '');
    const padded = bare.padStart(8, '0');
    return this.byDni[bare] || this.byDni[padded] || null;
  },

  stats(person) {
    const fechas = this.fechasActivas();
    const serie = [];
    let ok = 0;
    fechas.forEach((fecha) => {
      const raw = (person && person.dias && person.dias[fecha]) || null;
      const rec = raw && this.diaEnBloque(raw) ? raw : null;
      if (!rec) return;
      ok += 1;
      serie.push({
        fecha: fecha,
        label: this.fmtFecha(fecha),
        jarras: Number(rec.jarras) || 0,
        lic: rec.lic || '',
        huerto: rec.huerto || '',
        variedad: rec.variedad || '',
        bloque: rec.bloque || this.bloqueDe(rec.huerto, rec.variedad)
      });
    });
    const jarrasTotal = serie.reduce((s, d) => s + (Number(d.jarras) || 0), 0);
    const promedio = serie.length ? jarrasTotal / serie.length : 0;
    return {
      dni: person ? person.dni : '',
      nombre: person ? this.nombreLimpio(person.nombre, person.dni) : '',
      diasTrabajados: ok,
      jarrasTotal: jarrasTotal,
      promedio: promedio,
      serie: serie
    };
  },

  /** Resumen del día (sin DNI): personas y jarras del bloque activo. */
  statsDia(fecha) {
    const f = String(fecha || '').trim();
    const rows = [];
    let jarrasTotal = 0;
    Object.keys(this.byDni || {}).forEach((dni) => {
      const person = this.byDni[dni];
      const raw = person && person.dias && person.dias[f];
      if (!raw || !this.diaEnBloque(raw)) return;
      const jarras = Number(raw.jarras) || 0;
      if (!jarras) return;
      jarrasTotal += jarras;
      rows.push({
        dni: person.dni,
        nombre: this.nombreLimpio(person.nombre, person.dni),
        jarras: jarras,
        lic: raw.lic || '',
        huerto: raw.huerto || '',
        variedad: raw.variedad || '',
        bloque: raw.bloque || this.bloqueDe(raw.huerto, raw.variedad)
      });
    });
    rows.sort((a, b) => b.jarras - a.jarras);
    return {
      fecha: f,
      label: this.fmtFecha(f),
      personas: rows.length,
      jarrasTotal: jarrasTotal,
      promedio: rows.length ? jarrasTotal / rows.length : 0,
      top: rows.slice(0, 40)
    };
  }
};
