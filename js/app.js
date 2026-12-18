/* Interfaz: lee el Excel, llama a TargetCalc y pinta tablas, alertas y SQL. */
{
window.TARGET_APP_VERSION = '2026-12-18i';
const $ = i => document.getElementById(i);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = v => (Math.round(v * 100) / 100).toLocaleString('es-PE');
const C = window.TargetCalc;
const DEF = { minD: 16, cmp: 'le', fac: 0.5, round: 'ceil', openHalf: false, openInc: true };
const LSX = 'target-calc-excluir';
try { const v = localStorage.getItem(LSX); if (v) $('exc').value = v; } catch {}
let BOOK = null, R = null, selSup = '', limP = 60, limD = 80, autoFecha = '';


function params() {
  return {
    minD: +$('minD').value || 16, cmp: $('cmp').value, fac: +$('fac').value, round: $('round').value,
    openHalf: $('openHalf').checked, openInc: $('openInc').checked, fecha: $('fecha').value || '',
    exclude: $('exc').value.split(/\n+/)
  };
}

function run() {
  if (!BOOK) return;
  try { R = C.compute(BOOK, params()); } catch (e) { $('lead').textContent = 'Error en el cálculo: ' + e.message; return; }
  if (!$('fecha').value) { autoFecha = R.fecha; $('fecha').value = R.fecha; }
  const nD = R.p.minD; $('cmp').options[0].text = `${nD} días o menos (≤)`; $('cmp').options[1].text = `menos de ${nD} días (<)`;
  render();
}

function render() {
  const zone = $('zone').value, sup = $('sup').value, q = $('q').value.trim().toLowerCase();
  const m = (...v) => !q || v.some(x => String(x ?? '').toLowerCase().includes(q));
  const inView = s => (!sup || s === sup);
  const zOk = z => (!zone || z === zone);

  const S = R.sups.filter(o => inView(o.sup) && zOk(o.zone));
  const totP = R.proSQL.reduce((s, o) => s + o.tg, 0), totS = R.sups.reduce((s, o) => s + o.fin, 0);
  const desc = R.sups.reduce((s, o) => s + o.base - o.fin, 0), reps = R.sups.reduce((s, o) => s + o.rep, 0), halves = R.sups.reduce((s, o) => s + o.half, 0);
  $('lead').textContent = `${R.rows.length} filas en tg · ${R.proms.length} promotores con DNI válido · ${R.sups.length} supervisores · fecha de carga ${R.fecha}. Cambia las reglas y todo se recalcula al instante.`;
  $('kpis').innerHTML = [[fmt(totP), 'Target promotores'], [fmt(totS), 'Target supervisores'], [fmt(desc), 'Descontado por ' + R.signo + ' ' + R.p.minD + ' días', 1], [R.sups.reduce((s, o) => s + o.dbl, 0), 'Rutas con doble cobertura'], [R.multi.length, 'Promotores con 2+ supervisores', R.multi.length], [R.alerts.length, 'Alertas', R.alerts.length]]
    .map(([v, l, a]) => `<div class="kpi${a ? ' alert' : ''}"><b>${v}</b><span>${esc(l)}</span></div>`).join('');

  // alertas
  const nRed = R.alerts.filter(a => a.nivel !== 'info').length;
  $('nAl').textContent = R.alerts.length; $('tabAl').classList.toggle('hot', nRed > 0);
  const order = a => a.tipo.startsWith('Promotor con') ? 0 : a.nivel === 'info' ? 2 : 1;
  $('alerts').innerHTML = R.alerts.length ? [...R.alerts].sort((a, b) => order(a) - order(b)).map(a =>
    `<details class="al${a.nivel === 'info' ? ' info' : ''}" ${order(a) === 0 ? 'open' : ''}><summary>${esc(a.tipo)} <span>(${a.filas.length}) · ${esc(a.detalle)}</span></summary><ul>${a.filas.map(f => `<li>${esc(f).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>')}</li>`).join('')}</ul></details>`).join('')
    : '<p class="ok-msg">Sin alertas.</p>';

  // barras + tabla supervisores
  const mx = Math.max(1, ...S.map(o => o.base));
  $('bars').innerHTML = S.map(o => `<div class="br${selSup === o.sup ? ' on' : ''}" data-s="${esc(o.sup)}" title="${esc(o.sup)}: base ${fmt(o.base)}, final ${fmt(o.fin)}"><span>${esc(o.sup)}</span><span class="tr"><s style="width:${o.base / mx * 100}%"></s><i style="width:${o.fin / mx * 100}%"></i></span><b>${fmt(o.fin)}</b></div>`).join('');
  const sum = k => S.reduce((s, o) => s + o[k], 0);
  $('tSup').innerHTML = `<thead><tr><th>Supervisor</th><th>Zona</th><th class="n">Rutas</th><th class="n">Repetidas</th><th class="n">Doble cob.</th><th class="n">Excluidas</th><th class="n" title="Rutas cuyo promotor estuvo menos de los días mínimos; su target se multiplicó por el factor">Rutas ×${R.p.fac} (${R.signo === '<' ? '&lt;' : '≤'} ${R.p.minD} días)</th><th class="n">Target base</th><th class="n">Target final</th></tr></thead><tbody>` +
    S.map(o => `<tr><td>${esc(o.sup)}</td><td>${esc(o.zone)}</td><td class="n">${o.rutas}</td><td class="n">${o.rep}</td><td class="n">${o.dbl}</td><td class="n">${o.exc || 0}</td><td class="n">${o.half}</td><td class="n">${fmt(o.base)}</td><td class="n"><b>${fmt(o.fin)}</b></td></tr>`).join('') +
    `<tr><td><b>Total</b></td><td></td><td class="n">${sum('rutas')}</td><td class="n">${sum('rep')}</td><td class="n">${sum('dbl')}</td><td class="n">${sum('exc')}</td><td class="n">${sum('half')}</td><td class="n">${fmt(sum('base'))}</td><td class="n"><b>${fmt(sum('fin'))}</b></td></tr></tbody>`;

  // promotores
  const zoneOfSup = new Map(R.sups.map(o => [o.sup, o.zone]));
  const dMin = $('dMin').value === '' ? -1 : +$('dMin').value, dMax = $('dMax').value === '' ? 99 : +$('dMax').value;
  const P = R.proms.filter(o => o.sups.some(s => inView(s) && zOk(zoneOfSup.get(s))) && o.diasT >= dMin && o.diasT <= dMax && m(o.prom, o.dni, o.id_ur, ...o.sups));
  $('pCount').textContent = `${P.length} promotores · target ${fmt(P.reduce((s, o) => s + o.tg, 0))}`;
  $('tPro').innerHTML = `<thead><tr><th>Promotor</th><th>DNI</th><th>id_ur</th><th>id_ty</th><th>Último día h_cv</th><th>Supervisor</th><th class="n">Rutas</th><th class="n">Días en cobertura</th><th class="n">Target</th></tr></thead><tbody>` +
    P.slice(0, limP).map(o => `<tr><td>${esc(o.prom)}${o.multi ? ' <span class="tag half">2+ supervisores</span>' : ''}</td><td>${esc(o.dni)}</td><td>${esc(o.id_ur)}</td><td>${esc(o.id_ty)}</td><td>${esc(o.hFecha)}</td><td>${esc(o.sups.join(', '))}</td><td class="n">${o.rutas}</td><td class="n" title="${esc((o.cobIni || '') + ' → ' + (o.cobFin || ''))}">${o.diasT}</td><td class="n"><b>${fmt(o.tg)}</b></td></tr>`).join('') + '</tbody>';
  $('moreP').hidden = P.length <= limP; $('moreP').textContent = `Ver más (${P.length - limP} restantes)`;

  // SQL (siempre completo, no depende de los filtros de vista)
  const sp = C.promoterSQL(R, $('hP').value), ss = C.supervisorSQL(R, $('hS').value);
  $('sqlP').textContent = sp; $('sqlS').textContent = ss;
  $('nP').textContent = `${R.proSQL.length} filas · total ${fmt(totP)}`; $('nS').textContent = `${R.supSQL.length} filas · total ${fmt(R.supSQL.reduce((s, o) => s + o.tg, 0))}`;

  // detalle
  const D = R.det.filter(d => (!selSup || d.sup === selSup) && inView(d.sup) && zOk(d.zone) && (!$('onlyRep').checked || d.n > 1) && m(d.prom, d.dni, d.pos, d.pos_vv, d.id_vv, d.sup));
  $('tDet').innerHTML = `<thead><tr><th>Supervisor</th><th>POS</th><th>id_vv</th><th>Promotor</th><th>DNI</th><th>Inicio</th><th>Fin</th><th class="n">Días</th><th class="n">Target</th><th class="n">Target sup.</th><th>Decisión</th></tr></thead><tbody>` +
    D.slice(0, limD).map(d => `<tr class="${d.first && d.n > 1 ? 'grp' : ''}"><td>${esc(d.sup)}</td><td>${esc(d.pos)}${d.n > 1 || d.dbl ? ` <span class="tag${d.dbl ? ' dbl' : ''}">${d.dbl ? 'plan ' + d.cap + ' · ' : ''}×${d.n}</span>` : ''}</td><td>${esc(d.id_vv ?? '—')}</td><td>${esc(d.prom || d.cov)}</td><td>${esc(d.dni || '—')}</td><td>${esc(d.ini)}</td><td>${esc(d.fin)}</td><td class="n">${d.dias}</td><td class="n">${fmt(d.tg)}</td><td class="n">${d.use ? '<b>' + fmt(d.val) + '</b>' : '—'}</td><td><span class="tag ${d.excl ? 'ex' : d.use ? (d.half ? 'half' : 'ok') : 'no'}">${d.excl ? 'Excluida' : d.use ? (d.half ? 'Cuenta ×' + R.p.fac : 'Cuenta') : 'No cuenta'}</span> <small>${esc(d.why)}</small>${d.first ? xBtn(d) : ''}</td></tr>`).join('') + '</tbody>';
  $('clrSup').hidden = !selSup; $('clrSup').textContent = 'Quitar filtro: ' + selSup;
  $('moreD').hidden = D.length <= limD; $('moreD').textContent = `Ver más (${D.length - limD} restantes)`;
  render.D = D; render.P = P; render.S = S;
}

// botón Excluir / Incluir por ruta (escribe "Supervisor | POS" en la caja de exclusiones)
const exKey = d => `${d.sup} | ${d.pos}`;
const exLines = () => $('exc').value.split(/\n+/).map(x => x.trim()).filter(Boolean);
function xBtn(d) {
  const k = exKey(d), inBox = exLines().some(l => l.toLowerCase() === k.toLowerCase());
  if (d.excl && !inBox) return '';            // excluida desde la pestaña del Excel o por otra línea
  return ` <button type="button" class="xb" data-x="${esc(k)}">${inBox ? 'Volver a incluir' : 'Excluir'}</button>`;
}
function saveExc() { try { localStorage.setItem(LSX, $('exc').value); } catch {} }

function fillSel() {
  const rows = R ? R.rows : [];
  const z = [...new Set(rows.map(r => r.zone).filter(Boolean))].sort(), s = [...new Set(rows.map(r => r.sup))].sort();
  $('zone').innerHTML = '<option value="">Todas</option>' + z.map(v => `<option>${esc(v)}</option>`).join('');
  $('sup').innerHTML = '<option value="">Todos</option>' + s.map(v => `<option>${esc(v)}</option>`).join('');
}

function setBook(sheets, name) {
  BOOK = C.load(sheets); selSup = ''; $('fecha').value = ''; run(); fillSel(); render();
  $('srcName').textContent = 'Fuente: ' + name;
}

// copiar / descargar
const flash = (btn, txt, back) => { btn.textContent = txt; setTimeout(() => btn.textContent = back, 2200); };
async function copyText(t, btn, back) { try { await navigator.clipboard.writeText(t); flash(btn, 'Copiado', back); } catch { flash(btn, 'No se pudo copiar', back); } }
const tsv = rows => rows.map(r => r.map(v => String(v ?? '').replace(/\t|\n/g, ' ')).join('\t')).join('\n');
function download(text, name, btn) {
  try { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], { type: 'text/plain' })); a.download = name; document.body.appendChild(a); a.click(); a.remove(); }
  catch { flash(btn, 'Usa Copiar SQL', 'Descargar .sql'); }
}
$('cpSup').onclick = e => copyText(tsv([['Supervisor', 'Zona', 'Rutas', 'Repetidas', 'Doble cobertura', 'Excluidas', 'Rutas con factor (< dias minimos)', 'Target base', 'Target final'], ...render.S.map(o => [o.sup, o.zone, o.rutas, o.rep, o.dbl, o.exc, o.half, o.base, o.fin])]), e.target, 'Copiar tabla');
$('cpPro').onclick = e => copyText(tsv([['Promotor', 'DNI', 'id_ur', 'id_ty', 'Ultimo dia h_cv', 'Supervisor', 'Rutas', 'Dias en cobertura', 'Desde', 'Hasta', 'Target', '2+ supervisores'], ...render.P.map(o => [o.prom, o.dni, o.id_ur, o.id_ty, o.hFecha, o.sups.join(', '), o.rutas, o.diasT, o.cobIni, o.cobFin, o.tg, o.multi ? 'Sí' : ''])]), e.target, 'Copiar tabla');
$('cpDet').onclick = e => copyText(tsv([['Supervisor', 'POS', 'id_vv', 'Promotor', 'DNI', 'Inicio', 'Fin', 'Dias', 'Target', 'Target sup', 'Cuenta', 'Motivo'], ...render.D.map(d => [d.sup, d.pos, d.id_vv, d.prom, d.dni, d.ini, d.fin, d.dias, d.tg, d.use ? d.val : '', d.use ? 'Sí' : 'No', d.why])]), e.target, 'Copiar tabla');
$('cpSqlP').onclick = e => copyText($('sqlP').textContent, e.target, 'Copiar SQL');
$('cpSqlS').onclick = e => copyText($('sqlS').textContent, e.target, 'Copiar SQL');
$('dlSqlP').onclick = e => download($('sqlP').textContent, `target_promotor_${R.fecha}.sql`, e.target);
$('dlSqlS').onclick = e => download($('sqlS').textContent, `target_supervisor_${R.fecha}.sql`, e.target);
$('moreP').onclick = () => { limP += 200; render(); };
$('moreD').onclick = () => { limD += 300; render(); };
$('bars').onclick = e => { const b = e.target.closest('.br'); if (!b) return; selSup = selSup === b.dataset.s ? '' : b.dataset.s; limD = 80; render(); };

// eventos
['minD', 'cmp', 'fac', 'round', 'openHalf', 'openInc', 'fecha'].forEach(id => $(id).addEventListener('change', run));
['zone', 'sup', 'onlyRep'].forEach(id => $(id).addEventListener('change', () => { limP = 60; limD = 80; R && render(); }));
['q', 'hP', 'hS', 'dMin', 'dMax'].forEach(id => $(id).addEventListener('input', () => { limP = 60; limD = 80; R && render(); }));
$('reset').onclick = () => { for (const [k, v] of Object.entries(DEF)) { const el = $(k); if (el.type === 'checkbox') el.checked = v; else el.value = v; } $('fecha').value = ''; run(); };

$('tDet').addEventListener('click', e => {
  const b = e.target.closest('[data-x]'); if (!b) return;
  const k = b.dataset.x, L = exLines(), i = L.findIndex(l => l.toLowerCase() === k.toLowerCase());
  if (i >= 0) L.splice(i, 1); else L.push(k);
  $('exc').value = L.join('\n'); saveExc(); run();
});
let tEx; $('exc').addEventListener('input', () => { clearTimeout(tEx); tEx = setTimeout(() => { saveExc(); run(); }, 500); });
$('clrSup').onclick = () => { selSup = ''; render(); };

// filtro rápido de días trabajados
document.querySelectorAll('.pf [data-r]').forEach(b => b.onclick = () => { const [a, z] = b.dataset.r.split('-'); $('dMin').value = a ?? ''; $('dMax').value = z ?? ''; limP = 60; R && render(); });

// pestañas (con #hash para poder compartir la vista)
const TABS = { supervisores: 'sec-sup', promotores: 'sec-pro', detalle: 'sec-det', alertas: 'sec-al', sql: 'sec-sql' };
function showTab() {
  const h = location.hash.slice(1), id = TABS[h] || 'sec-sup';
  for (const sec of Object.values(TABS)) $(sec).hidden = sec !== id;
  document.querySelectorAll('#tabs a').forEach(a => a.setAttribute('aria-selected', a.dataset.t === id));
}
addEventListener('hashchange', showTab); showTab();
$('bars').addEventListener('click', () => { if (selSup) location.hash = 'detalle'; });

// subir Excel
$('upBtn').onclick = () => $('up').click();
$('up').onchange = async e => {
  const f = e.target.files[0]; if (!f) return;
  $('srcName').textContent = 'Leyendo ' + f.name + '…';
  try {
    if (!window.XLSX) throw new Error('no cargó el lector de Excel (revisa tu conexión)');
    const wb = XLSX.read(await f.arrayBuffer(), { cellDates: false });
    const sheets = {}; for (const n of wb.SheetNames) sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: null, raw: true });
    setBook(sheets, f.name);
  } catch (err) { $('srcName').textContent = 'No se pudo leer el archivo: ' + err.message; }
  e.target.value = '';
};

// datos precargados opcionales (data/preload.json). Si no existen, se pide subir el Excel.
fetch('data/preload.json').then(r => { if (!r.ok) throw 0; return r.json(); })
  .then(s => setBook(s, 'tg_202611.xlsx (precargado)'))
  .catch(() => { $('lead').textContent = 'Sube el Excel con las pestañas tg, m_pos, super, cv_first y h_cv para empezar.'; $('srcName').textContent = 'Sin archivo'; });
}
