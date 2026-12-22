/* Datos del Excel cargado en esta página. */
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

  fmtFecha(iso) {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[3] + '/' + m[2];
    return String(iso || '—');
  },

  bloqueDe(huerto, variedad) {
    const fold = (s) => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase();
    const h = fold(huerto);
    const v = fold(variedad);
    const sekoya = v.indexOf('sekoya') >= 0;
    const magica = v.indexOf('magic') >= 0;
    if (sekoya) return 'i';
    if (magica) return 'ii';
    if (/licapa\s*(iii|3)\b/.test(h)) return '';
    if (/licapa\s*(ii|2)\b/.test(h)) return 'ii';
    if (h === 'licapa' || /licapa\s*(i|1)\b/.test(h)) return 'i';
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
        apellidos: String(src.a || (by[key] && by[key].apellidos) || '').trim(),
        nombres: String(src.m || (by[key] && by[key].nombres) || '').trim(),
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
  }
};
