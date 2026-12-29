/** Pamokų žurnalas ir perkėlimai. @OnlyCurrentDoc */
const TZ = 'Europe/Vilnius';
const FIRST = 'vasaris';
const TABS = {
  Laikai: ['data', 'laikas', 'vaikas', 'kada pasirinko', 'kodas', 'perkelimas'],
  Perkelimai: ['id', 'nuo', 'iki', 'uzdaryta', 'sukurta'],
  Zurnalas: ['id', 'duomenys']
};
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const now_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
const isD_ = d => /^\d{4}-\d\d-\d\d$/.test(d);
const isT_ = t => /^\d\d:\d\d$/.test(t);
const isId_ = s => /^[a-z0-9]{1,40}$/.test(String(s || ''));
const by_ = (a, b) => (a.d + a.t).localeCompare(b.d + b.t);

function tab_(name) {
  const ss = SpreadsheetApp.getActive(), head = TABS[name];
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    put_(sh, 1, 1, [head]);
    if (name === 'Perkelimai') put_(sh, 2, 1, [[FIRST, '2027-02-01', '2027-02-05', '', now_()]]);
    if (name === 'Zurnalas') sh.hideSheet();
  }
  return sh;
}
function put_(sh, row, col, vals) { sh.getRange(row, col, vals.length, vals[0].length).setNumberFormat('@').setValues(vals); }
function read_(name) {
  const sh = tab_(name), n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, TABS[name].length).getValues().map((r, i) => ({ row: i + 2, v: r.map(x => String(x)) }));
}
function slots_() {
  return read_('Laikai').map(({ row, v }) => ({ row, d: v[0].trim(), t: v[1].trim(), name: v[2].trim(), when: v[3], tok: v[4], g: v[5] || FIRST })).filter(r => isD_(r.d) && isT_(r.t));
}
const rounds_ = () => read_('Perkelimai').map(({ row, v }) => ({ row, id: v[0], from: v[1], to: v[2], closed: !!v[3], made: v[4] })).filter(r => r.id);
const clean_ = s => String(s || '').replace(/[\x00-\x1f<>]/g, ' ').replace(/^[=+\-@\s']+/, '').trim().slice(0, 40);

function pub_(p) {
  const r = rounds_().find(x => x.id === (p || FIRST));
  if (!r) return { ok: false, err: 'none' };
  return { ok: true, now: now_(), from: r.from, to: r.to, closed: r.closed, slots: slots_().filter(s => s.g === r.id).map(s => ({ d: s.d, t: s.t, free: !s.name })).sort(by_) };
}
function admin_() {
  return {
    ok: true, now: now_(),
    rounds: rounds_().map(r => ({ id: r.id, from: r.from, to: r.to, closed: r.closed, made: r.made })),
    slots: slots_().map(s => ({ g: s.g, d: s.d, t: s.t, name: s.name, when: s.when })).sort(by_),
    students: read_('Zurnalas').map(({ v }) => ({ id: v[0], data: JSON.parse(v[1]) }))
  };
}

function doGet(e) { return out_(pub_(e && e.parameter && e.parameter.p)); }

function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad' }); }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out_({ ok: false, err: 'busy' });
  try { return out_(run_(q)); } catch (x) { return out_({ ok: false, err: 'fail' }); } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}

function run_(q) {
  if (q.act === 'pick' || q.act === 'cancel') return parent_(q);
  const key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (!key || q.key !== key) return { ok: false, err: 'key' };
  const g = q.g || FIRST;
  const at = isD_(q.d) ? slots_().find(s => s.g === g && s.d === q.d && s.t === q.t) : null;
  switch (q.act) {
    case 'all': return admin_();
    case 'save': case 'set': {
      if (!isId_(q.id)) return { ok: false, err: 'bad' };
      const sh = tab_('Zurnalas'), r = read_('Zurnalas').find(x => x.v[0] === q.id);
      if (q.act === 'save' && !r) return { ok: false, err: 'none' };
      const json = JSON.stringify(q.act === 'set' ? q.data : merge_(JSON.parse(r.v[1]), q.patch));
      if (json.length > 48000) return { ok: false, err: 'big' };
      put_(sh, r ? r.row : sh.getLastRow() + 1, 1, [[q.id, json]]);
      return { ok: true };
    }
    case 'round': {
      if (!isId_(q.g) || !isD_(q.from) || !isD_(q.to) || q.to < q.from) return { ok: false, err: 'bad' };
      const sh = tab_('Perkelimai');
      if (!rounds_().some(r => r.id === q.g)) put_(sh, sh.getLastRow() + 1, 1, [[q.g, q.from, q.to, '', now_()]]);
      add_(q.g, q.slots); break;
    }
    case 'slots': if (rounds_().some(r => r.id === g)) add_(g, q.slots); break;
    case 'close': { const r = rounds_().find(x => x.id === g); if (r) put_(tab_('Perkelimai'), r.row, 4, [[q.on ? 'taip' : '']]); break; }
    case 'drop': {
      const r = rounds_().find(x => x.id === g), mine = slots_().filter(s => s.g === g);
      if (mine.some(s => s.name)) return { ok: false, err: 'used' };
      mine.sort((a, b) => b.row - a.row).forEach(s => tab_('Laikai').deleteRow(s.row));
      if (r) tab_('Perkelimai').deleteRow(r.row); break;
    }
    case 'name': if (at) put_(tab_('Laikai'), at.row, 3, [[clean_(q.name), at.when || now_()]]); break;
    case 'free': if (at) tab_('Laikai').getRange(at.row, 3, 1, 3).clearContent(); break;
    case 'del': if (at && !at.name) tab_('Laikai').deleteRow(at.row); break;
    default: return { ok: false, err: 'bad' };
  }
  SpreadsheetApp.flush();
  return admin_();
}

function parent_(q) {
  const g = q.p || FIRST, r = rounds_().find(x => x.id === g), sh = tab_('Laikai');
  if (!r) return { ok: false, err: 'none' };
  const no = err => Object.assign(pub_(g), { ok: false, err });
  if (r.closed) return no('closed');
  const at = slots_().find(s => s.g === g && s.d === q.d && s.t === q.t);
  if (q.act === 'pick') {
    const name = clean_(q.name), tok = String(q.tok || '');
    if (!name || !/^[a-z0-9]{16,40}$/.test(tok)) return no('bad');
    if (!at || at.d + ' ' + at.t <= now_()) return no('gone');
    if (at.name) return no('taken');
    put_(sh, at.row, 3, [[name, now_(), tok]]);
  } else if (at && at.tok && at.tok === q.tok) sh.getRange(at.row, 3, 1, 3).clearContent();
  SpreadsheetApp.flush();
  return pub_(g);
}

function add_(g, list) {
  const have = slots_().filter(s => s.g === g).map(s => s.d + s.t), rows = [];
  (Array.isArray(list) ? list : []).slice(0, 200).forEach(([d, t]) => {
    if (isD_(d) && isT_(t) && have.indexOf(d + t) < 0) { have.push(d + t); rows.push([d, t, '', '', '', g]); }
  });
  const sh = tab_('Laikai');
  if (rows.length) put_(sh, sh.getLastRow() + 1, 1, rows);
}
function merge_(a, b) {
  const o = Object.assign({}, a);
  Object.keys(b || {}).forEach(k => {
    const v = b[k];
    if (v === null) delete o[k];
    else if (typeof v === 'object' && !Array.isArray(v)) o[k] = merge_(o[k] && typeof o[k] === 'object' ? o[k] : {}, v);
    else o[k] = v;
  });
  return o;
}
