/*
 * Cálculo de target de promotores y supervisores.
 * Lógica pura: recibe las hojas del Excel como arreglos de filas (array of arrays)
 * y devuelve tablas, alertas y las líneas SQL. Sin DOM, se puede probar en Node.
 *
 * Fuente de verdad: pestaña tg (Excel "limpio" de FFVV). Ante discrepancias, gana tg.
 *   tg        -> Account_int, Account_vv, Supervisor, Zone, pos, DNI, PROMOTOR,
 *                Status_coverage, FECHA_INICIO, FECHA_FIN, Target final
 *   m_pos     -> id_vv, pos, account_vv, pos_vv     (llave: Account_vv & pos -> id_vv)
 *   super     -> supervisor, id_ur, id_lv
 *   cv_first  -> Account_vv, POS_vv, DNI            (plan inicial: cobertura máxima por POS)
 *   h_cv      -> fecha, DNI, id_ur, id_ty, id_lv, id_ps, id_vv, id_zn, id_sup_cv
 *                (solo para datos del promotor, tomados del último día que aparece)
 *   excluir   -> (opcional) POS que NO cuentan para el supervisor: Supervisor (opcional), Account_vv (opcional),
 *                pos o id_vv, Motivo (opcional). El promotor sigue cobrando su target normal.
 */
(function (root) {
  'use strict';

  const DEFAULTS = {
    minD: 16,          // días del promotor en la cobertura (según fechas de tg)
    cmp: 'le',         // se aplica el factor si los días son 'le' (≤ minD) o 'lt' (< minD)
    fac: 0.5,          // factor si no llega a los días mínimos
    round: 'ceil',     // el target no puede ser decimal: 'ceil' (siempre al entero de arriba), 'round' (normal), 'floor' (abajo)
    openHalf: false,   // aplicar regla de días a rutas sin promotor
    openInc: true,     // incluir rutas sin promotor en el target del supervisor
    exclude: [],       // exclusiones escritas en la página: 'id_vv', 'POS' o 'Supervisor | POS'
    fecha: ''          // fecha de carga / último día del mes 'YYYY-MM-DD'; vacío = último FECHA_FIN de tg
  };

  const norm = v => String(v ?? '').trim().toUpperCase().replace(/\s+/g, ' ');
  const num = v => (v === null || v === undefined || v === '' || isNaN(+v)) ? null : +v;

  // Excel serial, Date o texto -> 'YYYY-MM-DD'
  function toISO(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return new Date(Date.UTC(1899, 11, 30) + Math.round(v * 864e5)).toISOString().slice(0, 10);
    if (v instanceof Date) return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return `${m[1]}-${m[2]}-${m[3]}`;
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    return null;
  }
  const dayN = iso => { if (!iso) return null; const [y, m, d] = iso.split('-').map(Number); return Date.UTC(y, m - 1, d) / 864e5; };

  // DNI siempre como texto de 8 dígitos (completa ceros a la izquierda). null si vacío, nulo o cero.
  function dni8(v) {
    if (v === null || v === undefined) return null;
    let s = String(v).trim().replace(/\.0+$/, '');
    if (s === '' || /^0+$/.test(s) || /^(null|nan|none|-)$/i.test(s)) return null;
    return /^\d+$/.test(s) && s.length < 8 ? s.padStart(8, '0') : s;
  }

  // Busca la hoja por nombre y la fila de encabezados; devuelve objetos {col: valor}
  function table(sheets, names, required, optional) {
    const key = Object.keys(sheets).find(k => names.some(n => k.trim().toLowerCase() === n));
    if (!key) { if (optional) return null; throw new Error(`No encontré la pestaña ${names.join(' / ')}`); }
    const A = sheets[key];
    const hi = A.findIndex(r => r && required.every(c => r.some(x => String(x ?? '').trim().toLowerCase() === c.toLowerCase())));
    if (hi < 0) throw new Error(`En la pestaña ${key} faltan columnas: ${required.join(', ')}`);
    const H = A[hi].map(h => String(h ?? '').trim());
    return A.slice(hi + 1).filter(r => r && r.some(x => x !== null && x !== '')).map(r => {
      const o = {}; H.forEach((h, i) => { if (h && !(h in o)) o[h] = r[i] ?? null; }); return o;
    });
  }

  function load(sheets) {
    return {
      tg: table(sheets, ['tg'], ['Supervisor', 'Account_vv', 'pos', 'DNI', 'FECHA_INICIO', 'FECHA_FIN', 'Target final']),
      mp: table(sheets, ['m_pos'], ['id_vv', 'pos', 'account_vv']),
      sp: table(sheets, ['super'], ['supervisor', 'id_ur', 'id_lv']),
      cf: table(sheets, ['cv_first'], ['Account_vv', 'POS_vv']),
      hc: table(sheets, ['h_cv'], ['fecha', 'DNI', 'id_ur', 'id_vv', 'id_ty', 'id_lv', 'id_ps']),
      ex: loadExclude(sheets)
    };
  }

  // Pestaña opcional "excluir": acepta columnas pos / POS_vv / id_vv, y opcionales Supervisor, Account_vv, Motivo
  function loadExclude(sheets) {
    const key = Object.keys(sheets).find(k => /^excluir/i.test(k.trim()));
    if (!key) return [];
    const A = sheets[key];
    const hi = A.findIndex(r => r && r.some(x => /^(pos|pos_vv|id_vv)$/i.test(String(x ?? '').trim())));
    if (hi < 0) throw new Error(`La pestaña ${key} necesita una columna pos, POS_vv o id_vv`);
    const H = A[hi].map(h => String(h ?? '').trim().toLowerCase());
    const col = (...n) => H.findIndex(h => n.includes(h));
    const ci = { sup: col('supervisor'), acc: col('account_vv'), pos: col('pos', 'pos_vv'), vv: col('id_vv'), mot: col('motivo', 'comentario', 'obs') };
    return A.slice(hi + 1).filter(r => r && r.some(x => x !== null && x !== '')).map(r => ({
      sup: ci.sup >= 0 ? r[ci.sup] : null, acc: ci.acc >= 0 ? r[ci.acc] : null, pos: ci.pos >= 0 ? r[ci.pos] : null,
      id_vv: ci.vv >= 0 ? num(r[ci.vv]) : null, motivo: ci.mot >= 0 ? r[ci.mot] : null, origen: 'pestaña ' + key
    })).filter(e => e.pos || e.id_vv != null);
  }

  function compute(book, opt) {
    const p = Object.assign({}, DEFAULTS, opt || {});
    const alerts = [];
    const R0 = { round: Math.round, ceil: Math.ceil, floor: Math.floor }[p.round] || Math.ceil;
    const warn = (tipo, detalle, filas, nivel) => alerts.push({ tipo, detalle, filas: filas || [], nivel: nivel || 'alerta' });

    // ---------- catálogos ----------
    const posMap = new Map(), posVVMap = new Map();     // ACCOUNT|POS -> id_vv  (pos y pos_vv)
    for (const r of book.mp) {
      const a = norm(r.account_vv), v = { id_vv: num(r.id_vv), pos_vv: r.pos_vv ?? r.pos };
      const k1 = a + '|' + norm(r.pos); if (!posMap.has(k1)) posMap.set(k1, v);
      const k2 = a + '|' + norm(r.pos_vv); if (r.pos_vv && !posVVMap.has(k2)) posVVMap.set(k2, v);
    }
    const byName = new Map();                           // POS -> id_vv solo si el nombre es único en m_pos
    for (const r of book.mp) { const k = norm(r.pos); const v = byName.get(k); if (v === undefined) byName.set(k, { id_vv: num(r.id_vv), pos_vv: r.pos_vv ?? r.pos }); else if (v && v.id_vv !== num(r.id_vv)) byName.set(k, null); }
    const findPos = (acc, pos, acc2) => posMap.get(norm(acc) + '|' + norm(pos)) || posVVMap.get(norm(acc) + '|' + norm(pos))
      || (acc2 != null && (posMap.get(norm(acc2) + '|' + norm(pos)) || posVVMap.get(norm(acc2) + '|' + norm(pos)))) || null;
    const findPosLoose = (acc, pos, acc2) => findPos(acc, pos, acc2) || byName.get(norm(pos)) || null;
    const supMap = new Map();
    for (const r of book.sp) if (r.supervisor) supMap.set(norm(r.supervisor), { id_ur: num(r.id_ur), id_lv: num(r.id_lv) });
    const supName = new Map(); for (const r of book.sp) if (r.supervisor && num(r.id_ur) != null && !supName.has(num(r.id_ur))) supName.set(num(r.id_ur), r.supervisor);

    // h_cv: último día de cada DNI (datos del promotor) y validaciones por DNI|id_vv
    const hLast = new Map(), hPair = new Map(), vvZn = new Map(), hSupDay = new Map();
    for (const r of book.hc) {
      const d = dni8(r.DNI), f = toISO(r.fecha); if (!d || !f) continue;
      const cur = hLast.get(d);
      if (!cur || f > cur.f) hLast.set(d, { f, id_ur: num(r.id_ur), id_ty: num(r.id_ty), id_lv: num(r.id_lv), id_ps: num(r.id_ps) });
      if (r.id_sup_cv != null) { const m = hSupDay.get(d) || []; m.push([f, num(r.id_sup_cv)]); hSupDay.set(d, m); }
      const k = d + '|' + num(r.id_vv); let o = hPair.get(k); if (!o) hPair.set(k, o = { sups: new Set(), ini: f, fin: f });
      if (r.id_sup_cv != null) o.sups.add(num(r.id_sup_cv)); if (f < o.ini) o.ini = f; if (f > o.fin) o.fin = f;
      if (r.id_zn != null) { const z = vvZn.get(num(r.id_vv)) || new Map(); z.set(num(r.id_zn), (z.get(num(r.id_zn)) || 0) + 1); vvZn.set(num(r.id_vv), z); }
    }

    // ---------- filas tg ----------
    const badDni = [];
    const rows = book.tg.filter(r => r.Supervisor).map((r, i) => {
      const ini = toISO(r.FECHA_INICIO), fin = toISO(r.FECHA_FIN), a = dayN(ini), b = dayN(fin);
      const pm = findPos(r.Account_vv, r.pos), dni = dni8(r.DNI);
      if (dni && !/^\d{8}$/.test(dni)) badDni.push(`${r.PROMOTOR} · DNI "${dni}"`);
      return {
        i, sup: String(r.Supervisor).trim(), zone: r.Zone ?? '', accInt: r.Account_int ?? '', accVV: r.Account_vv ?? '',
        pos: r.pos ?? '', id_vv: pm ? pm.id_vv : null, pos_vv: pm ? pm.pos_vv : null,
        dni, prom: r.PROMOTOR ?? '', cov: r.Status_coverage ?? '',
        ini, fin, dias: (a != null && b != null) ? b - a + 1 : 0, fd: b ?? 0, tg: num(r['Target final']) ?? 0
      };
    });
    if (!rows.length) throw new Error('La pestaña tg no tiene filas');
    const fecha = p.fecha || rows.reduce((m, r) => (r.fin && r.fin > m ? r.fin : m), '');

    // Días del promotor en la cobertura = de su primera fecha de inicio a su última fecha fin en tg (todo el mes,
    // sin importar en cuántos POS estuvo ni cuántos días en cada uno). Ej.: entró el 01 y su último día fue el 21 → 21 días.
    const ten = new Map();
    for (const r of rows) if (r.dni && r.ini && r.fin) { const t = ten.get(r.dni); if (!t) ten.set(r.dni, { ini: r.ini, fin: r.fin }); else { if (r.ini < t.ini) t.ini = r.ini; if (r.fin > t.fin) t.fin = r.fin; } }
    ten.forEach(t => { t.dias = dayN(t.fin) - dayN(t.ini) + 1; });
    for (const r of rows) { const t = r.dni && ten.get(r.dni); r.diasCob = t ? t.dias : r.dias; r.cobIni = t ? t.ini : r.ini; r.cobFin = t ? t.fin : r.fin; }
    const corto = d => p.cmp === 'lt' ? d < p.minD : d <= p.minD;
    const signo = p.cmp === 'lt' ? '<' : '≤';
    if (badDni.length) warn('DNI que no tiene 8 dígitos', 'El DNI se trata como texto de 8 dígitos. Estos no cumplen el formato.', badDni);

    // zona -> id_zn: mayoría de id_zn en h_cv para los POS de cada zona de tg
    const zoneCnt = new Map();
    for (const r of rows) { const z = vvZn.get(r.id_vv); if (!z) continue; const c = zoneCnt.get(norm(r.zone)) || new Map(); for (const [id, n] of z) c.set(id, (c.get(id) || 0) + n); zoneCnt.set(norm(r.zone), c); }
    const zoneMap = new Map([...zoneCnt].map(([z, c]) => [z, [...c].sort((a, b) => b[1] - a[1])[0][0]]));

    const sinVV = rows.filter(r => r.id_vv == null);
    if (sinVV.length) warn('POS sin id_vv', 'No se encontró Account_vv & pos en m_pos. Salen con id_vv NULL.', sinVV.map(r => `${r.accVV} · ${r.pos} (${r.sup})`));
    const sinZn = [...new Set(rows.filter(r => !zoneMap.has(norm(r.zone))).map(r => r.zone))];
    if (sinZn.length) warn('Zona sin id_zn', 'No se pudo deducir el id_zn desde h_cv.', sinZn);
    const sinSup = [...new Set(rows.filter(r => !supMap.get(norm(r.sup))?.id_ur).map(r => r.sup))];
    if (sinSup.length) warn('Supervisor sin id_ur', 'No está en la pestaña super.', sinSup);
    const sinLv = [...new Set(rows.filter(r => { const s = supMap.get(norm(r.sup)); return s && s.id_lv == null; }).map(r => r.sup))];
    if (sinLv.length) warn('Supervisor sin id_lv', 'En la pestaña super no tiene nivel. Sale como NULL en el SQL.', sinLv);

    // promotor con más de un supervisor en el mes (según tg)
    const bySupD = new Map();
    for (const r of rows) if (r.dni) { let o = bySupD.get(r.dni); if (!o) bySupD.set(r.dni, o = { prom: r.prom, sups: new Map() });
      const s = o.sups.get(r.sup) || { ini: r.ini, fin: r.fin }; if (r.ini < s.ini) s.ini = r.ini; if (r.fin > s.fin) s.fin = r.fin; o.sups.set(r.sup, s); }
    const multi = [...bySupD.entries()].filter(([, o]) => o.sups.size > 1).map(([dni, o]) => ({ dni, prom: o.prom, id_ur: hLast.get(dni)?.id_ur ?? null,
      sups: [...o.sups.entries()].map(([s, v]) => {
        // id del supervisor en super (el que va al SQL) y el id_sup_cv que figura en h_cv para ese promotor en esas fechas
        const cv = [...new Set((hSupDay.get(dni) || []).filter(([f]) => f >= v.ini && f <= v.fin).map(x => x[1]))];
        return { sup: s, id_sup: supMap.get(norm(s))?.id_ur ?? null, id_sup_cv: cv, ini: v.ini, fin: v.fin };
      }).sort((a, b) => a.ini.localeCompare(b.ini) || a.fin.localeCompare(b.fin)) }));
    if (multi.length) warn('Promotor con más de un supervisor', 'Estuvo con más de un supervisor en el mes. Su target va a cada supervisor según la ruta. Se considera el id_sup (pestaña super), que es el que va al SQL; id_sup_cv es solo referencia de h_cv (≠ si no coincide).',
      multi.map(m => `${m.prom} (DNI ${m.dni} · **id_ur ${m.id_ur ?? '—'}**): ` + m.sups.map(s => `${s.sup} [**id_sup ${s.id_sup ?? '—'}** · id_sup_cv ${s.id_sup_cv.length ? s.id_sup_cv.join('/') : '—'}${s.id_sup_cv.length && !s.id_sup_cv.includes(s.id_sup) ? ' ≠' : ''}] ${s.ini.slice(5)}→${s.fin.slice(5)}`).join(' | ')));

    // supervisor con más de una zona / zona con más de un supervisor (según tg)
    const supZ = new Map(), zSup = new Map();
    for (const r of rows) { (supZ.get(r.sup) || supZ.set(r.sup, new Set()).get(r.sup)).add(r.zone); (zSup.get(r.zone) || zSup.set(r.zone, new Set()).get(r.zone)).add(r.sup); }
    const sz = [...supZ].filter(([, z]) => z.size > 1).map(([s, z]) => `${s}: ${[...z].join(', ')}`);
    if (sz.length) warn('Supervisor con más de una zona', 'En tg el supervisor aparece en varias zonas.', sz);
    const zs = [...zSup].filter(([, x]) => x.size > 1).map(([z, x]) => `${z}: ${[...x].join(', ')}`);
    if (zs.length) warn('Zona con más de un supervisor', 'En tg la zona aparece con varios supervisores.', zs);

    // filas duplicadas exactas
    const seen = new Set(), dup = [];
    for (const r of rows) { const k = [r.sup, r.dni, norm(r.accVV), norm(r.pos), r.ini, r.fin].join('|'); if (seen.has(k)) dup.push(r); else seen.add(k); }
    if (dup.length) warn('Filas duplicadas', 'Misma fila repetida en tg (supervisor, DNI, POS y fechas).', dup.map(r => `${r.prom || r.cov} · ${r.pos} (${r.sup}) target ${r.tg}`));

    // validación tg vs h_cv (gana tg)
    const supDiff = [], noH = [];
    for (const r of rows) if (r.dni && r.id_vv != null) {
      const h = hPair.get(r.dni + '|' + r.id_vv);
      if (!h) { noH.push(`${r.prom} (${r.dni}) · ${r.pos}`); continue; }
      const id = supMap.get(norm(r.sup))?.id_ur;
      if (id != null && h.sups.size && !h.sups.has(id)) supDiff.push(`${r.prom} · ${r.pos}: tg dice ${r.sup}, h_cv dice ${[...h.sups].map(s => supName.get(s) || s).join(', ')}`);
    }
    if (supDiff.length) warn('Supervisor distinto en h_cv', 'Se usó el supervisor de tg.', supDiff, 'info');
    if (noH.length) warn('DNI + POS no está en h_cv', 'La fila de tg se usa igual; los datos del promotor salen de su último día en h_cv.', noH, 'info');

    // ---------- plan inicial (cv_first): cobertura máxima por POS ----------
    const plan = new Map(), cfNoVV = [], cfFix = [];
    for (const r of book.cf) {
      if (!r.POS_vv) continue;
      const pm = findPos(r.Account_vv, r.POS_vv, r.Account_int) || findPosLoose(r.Account_vv, r.POS_vv, r.Account_int);
      const k = pm ? 'VV:' + pm.id_vv : 'POS:' + norm(r.Account_vv) + '|' + norm(r.POS_vv);
      if (!pm) cfNoVV.push(`${r.Account_vv} · ${r.POS_vv}`);
      else if (!findPos(r.Account_vv, r.POS_vv)) cfFix.push(`${r.POS_vv}: Account_vv "${r.Account_vv ?? ''}" no cruza; se encontró por ${findPos(r.Account_vv, r.POS_vv, r.Account_int) ? 'Account_int' : 'nombre de POS'} (id_vv ${pm.id_vv})`);
      plan.set(k, (plan.get(k) || 0) + 1);
    }
    if (cfFix.length) warn('cv_first con Account_vv a corregir', 'El POS se cruzó igual, pero conviene corregir la cuenta en cv_first.', cfFix, 'info');
    if (cfNoVV.length) warn('POS de cv_first sin id_vv', 'No se encontró en m_pos; se cruza por nombre.', [...new Set(cfNoVV)], 'info');
    const planOf = r => plan.get(r.id_vv != null ? 'VV:' + r.id_vv : 'POS:' + norm(r.accVV) + '|' + norm(r.pos));

    // ---------- supervisor ----------
    // Ruta = supervisor + id_vv. Coberturas que cuentan = promotores distintos activos el último día del mes,
    // con tope en el plan inicial (cv_first), mínimo 1.
    const G = new Map();
    for (const r of rows) { const k = r.sup + '|' + (r.id_vv ?? 'POS:' + norm(r.accVV + r.pos)); (G.get(k) || G.set(k, []).get(k)).push(r); }
    // exclusiones manuales (pestaña excluir + caja de la página)
    const exList = (book.ex || []).concat((p.exclude || []).map(t => String(t).trim()).filter(Boolean).map(t => {
      const [a, b] = t.includes('|') ? t.split('|').map(x => x.trim()) : [null, t];
      return { sup: a, pos: num(b) == null ? b : null, id_vv: num(b), acc: null, motivo: null, origen: 'página' };
    }));
    const exHit = new Set();
    const exOf = r => {
      for (let i = 0; i < exList.length; i++) {
        const e = exList[i];
        if (e.sup && norm(e.sup) !== norm(r.sup)) continue;
        if (e.acc && norm(e.acc) !== norm(r.accVV)) continue;
        const okVV = e.id_vv != null && e.id_vv === r.id_vv;
        const okPos = e.pos && (norm(e.pos) === norm(r.pos) || norm(e.pos) === norm(r.pos_vv));
        if (okVV || okPos) { exHit.add(i); return e; }
      }
      return null;
    };
    const det = [], sobre = [], noPlan = [];
    for (const [k, g] of G) {
      const ex = exOf(g[0]);
      if (ex) {
        g.forEach((r, j) => det.push(Object.assign({}, r, { grp: k, first: j === 0, n: g.length, rep: false, slots: 0, cap: planOf(r) || 1, act: 0, dbl: false, use: false, half: false, val: 0, excl: true,
          why: 'Excluida manualmente' + (ex.motivo ? ': ' + ex.motivo : '') + ` (${ex.origen})` })));
        continue;
      }
      const cap0 = planOf(g[0]);
      const cap = cap0 || 1;
      if (!cap0) noPlan.push(`${g[0].pos} (${g[0].sup})`);
      const act = new Set(g.filter(r => r.fin === fecha && r.dni).map(r => r.dni)); // promotores distintos al último día
      // los cupos OPEN / SUPERVISOR (sin DNI) activos al último día también ocupan una cobertura del plan
      const vac = g.filter(r => r.fin === fecha && !r.dni).length;
      const slots = Math.min(cap, Math.max(1, act.size + vac));
      if (act.size > cap) sobre.push(`${g[0].pos} (${g[0].sup}): ${act.size} activos al ${fecha}, plan ${cap}`);
      // con 1 cobertura: más días y luego más cercano a fin de mes.
      // con doble cobertura: primero los activos el último día del mes (promotores o cupos OPEN), luego la misma regla.
      const lastDay = r => (slots > 1 && r.fin === fecha) ? 1 : 0;
      // si hay promotores con target 0 y otros con target > 0, siempre ganan los de target > 0
      const conTg = r => (r.tg > 0 ? 1 : 0);
      const s = [...g].sort((a, b) => conTg(b) - conTg(a) || lastDay(b) - lastDay(a) || b.dias - a.dias || b.fd - a.fd || b.tg - a.tg);
      const chosen = new Set(), used = new Set();
      for (const r of s) { if (chosen.size >= slots) break; const id = r.dni || 'fila' + r.i; if (used.has(id)) continue; used.add(id); chosen.add(r); }
      const multiSlot = slots > 1;
      g.forEach((r, j) => {
        let use = chosen.has(r), why = '';
        if (!use) why = 'Descartada: ' + (r.dni && [...chosen].some(c => c.dni === r.dni) ? 'mismo promotor ya contado en la ruta' : r.tg === 0 && [...chosen].some(c => c.tg > 0) ? 'tiene target 0 y otro promotor de la ruta sí tiene target' : 'otro promotor estuvo más días o más cerca de fin de mes');
        if (use && !r.dni && !p.openInc) { use = false; why = 'Ruta sin promotor excluida'; }
        let half = false, val = 0;
        if (use) {
          half = corto(r.diasCob) && (!!r.dni || p.openHalf);
          val = half ? R0(r.tg * p.fac) : r.tg;
          why = (multiSlot ? `Doble cobertura (${slots} de plan ${cap})` : g.length > 1 ? 'Elegida en ruta repetida' : 'Ruta única') + (half ? ` · ${r.diasCob} días en la cobertura (${r.cobIni.slice(5)}→${r.cobFin.slice(5)}) ${signo} ${p.minD}: ${r.tg} × ${p.fac} = ${val}` : '');
        }
        det.push(Object.assign({}, r, { grp: k, first: j === 0, n: g.length, rep: g.length > slots, slots, cap, act: act.size, dbl: multiSlot, use, half, val, why }));
      });
    }
    const exUsed = [...exHit].map(i => exList[i]);
    if (exUsed.length) warn('POS excluidos del target de supervisor', 'Excluidos a mano. No suman al supervisor; el promotor sigue cobrando su target.',
      det.filter(d => d.excl && d.first).map(d => { const t = det.filter(x => x.grp === d.grp).reduce((s, x) => s + x.tg, 0);
        return `${d.pos} (${d.sup}) · ${d.n} fila${d.n > 1 ? 's' : ''} en tg, target ${t} · ${d.why.replace('Excluida manualmente', '').replace(/^: /, 'motivo: ')}`; }), 'info');
    const exMiss = exList.filter((e, i) => !exHit.has(i));
    if (exMiss.length) warn('Exclusión que no encontró el POS', 'Revisa que el nombre del POS o el id_vv estén bien escritos.', exMiss.map(e => `${e.sup ? e.sup + ' | ' : ''}${e.pos ?? e.id_vv} (${e.origen})`));
    if (sobre.length) warn('Más cobertura que el plan inicial', 'Al último día del mes hay más promotores que en cv_first. Solo cuentan los del plan (nunca más).', sobre);
    if (noPlan.length) warn('POS que no está en cv_first', 'No figura en el plan inicial; se considera cobertura 1.', [...new Set(noPlan)], 'info');
    det.sort((a, b) => a.sup.localeCompare(b.sup) || String(a.pos).localeCompare(String(b.pos)) || (b.use - a.use) || b.dias - a.dias);

    const S = new Map();
    for (const d of det) {
      let o = S.get(d.sup); if (!o) S.set(d.sup, o = { sup: d.sup, zone: d.zone, rutas: new Set(), rep: new Set(), dbl: new Set(), exc: new Set(), excTg: 0, half: 0, base: 0, fin: 0 });
      if (d.excl) { o.exc.add(d.grp); o.excTg += d.tg; }
      o.rutas.add(d.grp); if (d.rep) o.rep.add(d.grp); if (d.dbl) o.dbl.add(d.grp);
      if (d.use) { o.base += d.tg; o.fin += d.val; if (d.half) o.half++; }
    }
    const sups = [...S.values()].map(o => Object.assign(o, { rutas: o.rutas.size, rep: o.rep.size, dbl: o.dbl.size, exc: o.exc.size })).sort((a, b) => b.fin - a.fin);

    // SQL supervisor: (fecha, id_sup_tg, id_zn, id_vv, 'Account_int', tg_sup, id_lv)
    const SQ = new Map();
    for (const d of det) if (d.use) {
      const s = supMap.get(norm(d.sup)) || {}, zn = zoneMap.get(norm(d.zone)) ?? null;
      const k = [s.id_ur, zn, d.id_vv, d.accInt, s.id_lv].join('|');
      const o = SQ.get(k) || { id_sup: s.id_ur ?? null, id_zn: zn, id_vv: d.id_vv, acc: d.accInt, id_lv: s.id_lv ?? null, tg: 0 };
      o.tg += d.val; SQ.set(k, o);
    }
    const supSQL = [...SQ.values()].sort((a, b) => (a.id_sup ?? 0) - (b.id_sup ?? 0) || (a.id_vv ?? 0) - (b.id_vv ?? 0));

    // ---------- promotores ----------
    // Datos del promotor (id_ur, id_ty, id_ps, id_lv) = su último día en h_cv.
    const PQ = new Map(), noCv = [];
    for (const r of rows) {
      if (!r.dni) continue;
      const h = hLast.get(r.dni);
      if (!h) { noCv.push(r); continue; }
      const k = [h.id_ur, r.id_vv, h.id_ty, h.id_ps, h.id_lv].join('|');
      const o = PQ.get(k) || { id_ur: h.id_ur, id_vv: r.id_vv, id_ty: h.id_ty, id_ps: h.id_ps, id_lv: h.id_lv, hFecha: h.f, tg: 0, prom: r.prom, dni: r.dni, sup: new Set(), pos: r.pos_vv || r.pos, dias: 0 };
      o.tg += r.tg; o.sup.add(r.sup); o.dias = Math.max(o.dias, r.dias); PQ.set(k, o);
    }
    if (noCv.length) warn('DNI sin datos en h_cv', 'No se encontró el DNI en h_cv; esas filas no salen en el SQL de promotores.', noCv.map(r => `${r.prom} (${r.dni}) · ${r.pos}`));
    const proSQL = [...PQ.values()].map(o => Object.assign(o, { sup: [...o.sup] })).sort((a, b) => a.id_ur - b.id_ur || (a.id_vv ?? 0) - (b.id_vv ?? 0));

    // días del promotor en la cobertura (ver 'ten' arriba)
    const P = new Map();
    for (const o of proSQL) { let q = P.get(o.dni); if (!q) P.set(o.dni, q = { dni: o.dni, prom: o.prom, id_ur: o.id_ur, id_ty: o.id_ty, hFecha: o.hFecha, sups: new Set(), rutas: 0, dias: 0, tg: 0 }); o.sup.forEach(s => q.sups.add(s)); q.rutas++; q.dias = Math.max(q.dias, o.dias); q.tg += o.tg; }
    const proms = [...P.values()].map(q => Object.assign(q, { sups: bySupD.get(q.dni) ? [...bySupD.get(q.dni).sups.entries()].sort((x, y) => x[1].ini.localeCompare(y[1].ini)).map(x => x[0]) : [...q.sups], multi: q.sups.size > 1, diasT: ten.get(q.dni)?.dias || 0, cobIni: ten.get(q.dni)?.ini, cobFin: ten.get(q.dni)?.fin })).sort((a, b) => b.tg - a.tg);

    return { p, fecha, signo, rows, det, sups, proms, supSQL, proSQL, multi, alerts, zoneMap };
  }

  const sqlNum = v => (v === null || v === undefined || Number.isNaN(v)) ? 'NULL' : String(Math.round(v * 10000) / 10000);
  const sqlStr = v => v === null || v === undefined ? 'NULL' : `'${String(v).replace(/'/g, "''")}'`;

  // Mismo formato que la columna de Excel: una tupla por línea terminada en coma.
  // Si se pasa un encabezado INSERT, se arma la sentencia completa y termina en ';'.
  function toSQL(list, tuple, header) {
    const lines = list.map(tuple);
    if (header && header.trim()) return header.trim() + '\n' + lines.join(',\n') + ';';
    return lines.map(l => l + ',').join('\n');
  }
  const promoterSQL = (R, header) => toSQL(R.proSQL, o => `(${sqlStr(R.fecha)},${sqlNum(o.id_ur)},${sqlNum(o.id_vv)},${sqlNum(o.id_ty)},${sqlNum(o.id_ps)},${sqlNum(o.id_lv)},${sqlNum(o.tg)})`, header);
  const supervisorSQL = (R, header) => toSQL(R.supSQL, o => `(${sqlStr(R.fecha)},${sqlNum(o.id_sup)},${sqlNum(o.id_zn)},${sqlNum(o.id_vv)},${sqlStr(o.acc)},${sqlNum(o.tg)},${sqlNum(o.id_lv)})`, header);

  const api = { VERSION: '2026-12-18i', DEFAULTS, load, compute, promoterSQL, supervisorSQL, toISO, dni8 };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.TargetCalc = api;
})(typeof self !== 'undefined' ? self : this);
