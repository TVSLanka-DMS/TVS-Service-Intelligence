/* Excel reading, duplicate removal, dealer totals and encryption. Shared by admin.html, index.html and the tests. */
(function (g) {
  const norm = v => String(v ?? '').trim().replace(/\s+/g, ' ');
  const key = v => norm(v).toLowerCase();
  const num = v => (typeof v === 'number' ? v : parseFloat(String(v ?? '').replace(/,/g, ''))) || 0;
  const code = v => { const s = norm(v).replace(/\.0+$/, ''); return /^\d+$/.test(s) ? s : ''; };
  const MON = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

  function ymd(v) {                       // Excel serial, "2026-12-21 ..." or "21/12/2026" -> [y,m,d]
    if (typeof v === 'number') { const d = new Date(Math.round((v - 25569) * 864e5)); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; }
    const s = norm(v); let m;
    if ((m = s.match(/^(\d{4})-(\d\d?)-(\d\d?)/))) return [+m[1], +m[2], +m[3]];
    if ((m = s.match(/^(\d\d?)[-\/.](\d\d?)[-\/.](\d{4})/))) return [+m[3], +m[2], +m[1]];
    return null;
  }
  const rows = (wb, name, X) => X.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null, blankrows: false });
  function findHeader(rs, must) {
    for (let i = 0; i < Math.min(rs.length, 15); i++) { const h = rs[i].map(key); if (must.every(m => h.includes(m))) return i; }
    return -1;
  }
  const sheetLike = (wb, re) => wb.SheetNames.find(n => re.test(n));

  function asOn(wb, X) {                  // "DMS Healthwatch Report as on 21-12-2026"
    const n = sheetLike(wb, /healthwatch/i); if (!n) return null;
    for (const r of rows(wb, n, X).slice(0, 5)) for (const c of r) { const m = norm(c).match(/as on (\d\d?-\d\d?-\d{4})/i); if (m) return ymd(m[1]); }
    return null;
  }

  function readJobs(wb, X) {
    const must = ['dealer id', 'branch id', 'job card id', 'frame number', 'job card date', 'service type'];
    for (const n of wb.SheetNames) {
      const rs = rows(wb, n, X), hi = findHeader(rs, must); if (hi < 0) continue;
      const h = rs[hi].map(key), c = x => h.indexOf(x);
      const km = h.findIndex(x => /^kilomet(er|re)s?$/.test(x));
      if (km < 0) throw Error('Job card file: "Kilometers" column not found.');
      const st = c('status description'); if (st < 0) throw Error('Job card file: "Status Description" column not found.');
      const [D, B, J, F, DT, S, NM, CT] = [...must, 'dealer name', 'city'].map(c);
      const seen = new Set(), dealers = {}, months = {}; let total = 0, last = 0, badDate = 0;
      const uniq = [];
      for (let i = hi + 1; i < rs.length; i++) {
        const r = rs[i], id = code(r[D]); if (!id || r[J] == null) continue;   // skips "Applied filters" footer
        total++;
        const k = [id, code(r[B]) || norm(r[B]), norm(r[J]), norm(r[F]).toUpperCase(), Math.round(num(r[km]) * 100)].join('|');
        if (seen.has(k)) continue; seen.add(k);
        const d = ymd(r[DT]); if (!d) { badDate++; continue; }
        const mk = d[0] + '-' + String(d[1]).padStart(2, '0'); months[mk] = (months[mk] || 0) + 1;
        uniq.push([r, id, d, mk]);
      }
      if (!uniq.length) throw Error('Job card file: no job cards found.');
      const month = Object.keys(months).sort().pop(); let used = 0;
      for (const [r, id, d, mk] of uniq) {
        if (mk !== month) continue; used++;
        const o = dealers[id] ||= { name: norm(r[NM]), town: norm(r[CT]), n: 0, paid: 0, free: 0, open: 0, daily: Array(31).fill(0) };
        const s = key(r[S]), t = key(r[st]);
        o.n++; o.daily[d[2] - 1]++; last = Math.max(last, d[2]);
        if (s === 'paid service') o.paid++; else if (s.includes('free service')) o.free++;
        if (t !== 'closed' && t !== 'cancelled') o.open++;
      }
      return { month, lastDay: last, raw: total, unique: seen.size, used, badDate, dealers };
    }
    return null;
  }

  /* Outlets that INFLOW DEALER WISE leaves out. Their target comes from the named row of INFLOW ACHIEVEMENT. */
  const OUTLETS = { '70157': { name: 'TVS Lanka Pvt Ltd (C14)', town: 'Colombo', exec: 'Pradeep', row: 'c 14' } };
  function outletTargets(wb, X) {
    const n = sheetLike(wb, /inflow achievement/i), out = {}; if (!n) return out;
    const rs = rows(wb, n, X), hi = findHeader(rs, ['rm', 'executive']); if (hi < 0) return out;
    const cols = rs[hi].map((x, i) => [key(x).match(/^([a-z]{3})[a-z]* total target$/), i]).filter(c => c[0]);
    for (const id in OUTLETS) { const r = rs.find(r => r.some(c => key(c) === OUTLETS[id].row)); if (r) for (const [m, i] of cols) (out[id] ||= {})[MON.indexOf(m[1].toUpperCase()) + 1] = Math.round(num(r[i])); }
    return out;
  }

  function readInflow(wb, X) {
    const n = sheetLike(wb, /inflow dealer wise/i); if (!n) return null;
    const rs = rows(wb, n, X), hi = findHeader(rs, ['dms code', 'new se', 'dealer name']);
    if (hi < 0) throw Error('Inflow report: DMS CODE / NEW SE / DEALER NAME headings not found.');
    const h = rs[hi].map(key), c = x => h.indexOf(x), tcol = {};
    h.forEach((x, i) => { const m = x.match(/^([a-z]{3})[a-z]* total target$/); if (m) { const k = MON.indexOf(m[1].toUpperCase()); if (k >= 0) tcol[k + 1] = i; } });
    const dealers = {};
    for (const r of rs.slice(hi + 1)) {
      const id = code(r[c('dms code')]), exec = norm(r[c('new se')]); if (!id || !exec) continue;
      const t = {}; for (const m in tcol) t[m] = Math.round(num(r[tcol[m]]));
      dealers[id] = { name: norm(r[c('dealer name')]), town: norm(r[c('town')]), dist: norm(r[c('district')]), exec, t };
    }
    const ot = outletTargets(wb, X);
    for (const id in OUTLETS) if (!dealers[id]) { const { name, town, exec } = OUTLETS[id]; dealers[id] = { name, town, dist: '', exec, t: ot[id] || {} }; }
    const a = asOn(wb, X);
    return { year: a ? a[0] : null, dealers };
  }

  function readPsf(wb, X) {
    const n = sheetLike(wb, /psf dealer wise/i); if (!n) return null;
    const rs = rows(wb, n, X), hi = findHeader(rs, ['dms code', 'psf due', 'psf done']);
    if (hi < 0) throw Error('PSF report: DMS CODE / PSF Due / PSF Done headings not found.');
    const h = rs[hi].map(key), c = x => h.indexOf(x), dealers = {};
    for (const r of rs.slice(hi + 1)) {
      const id = code(r[c('dms code')]); if (!id) continue;
      dealers[id] = { name: norm(r[c('dealer name')]), exec: norm(r[c('new se')]), due: num(r[c('psf due')]), done: num(r[c('psf done')]), dis: num(r[c('dissatisfied')]), att: num(r[c('dissatisfied customers attended')]) };
    }
    return { asOn: asOn(wb, X), dealers };
  }

  function readWorkbook(wb, X) {          // returns {kind, data}; the sheet contents decide, not the file name
    for (const [kind, f] of [['psf', readPsf], ['inflow', readInflow], ['jobs', readJobs]]) { const data = f(wb, X); if (data) return { kind, data }; }
    throw Error('Not a job card dump, inflow report or PSF report.');
  }

  const UNASSIGNED = 'Not assigned';
  /* Names in the reports -> names on the dashboard */
  const RENAME = { 'vacant b': 'Kirishanthan' };
  const execName = n => RENAME[key(n)] || n;
  /* src = {jobs, inflow, psf} -> one row per dealer for the dashboard */
  function build(src) {
    const { jobs, inflow, psf } = src; if (!jobs) return null;
    const [y, m] = jobs.month.split('-').map(Number), warn = [];
    const yearOk = inflow && (!inflow.year || inflow.year === y);
    const psfOk = psf && (!psf.asOn || (psf.asOn[0] === y && psf.asOn[1] === m));
    if (!inflow) warn.push('No inflow report yet: executives and targets are missing.');
    else if (!yearOk) warn.push(`Inflow report is for ${inflow.year}, job cards are for ${jobs.month}: targets hidden.`);
    else if (!Object.values(inflow.dealers).some(d => d.t[m] > 0)) warn.push(`Inflow report has no ${MON[m - 1]} targets.`);
    if (yearOk) for (const id in OUTLETS) if (jobs.dealers[id] && !(inflow.dealers[id]?.t[m] > 0)) warn.push(`No target found for ${OUTLETS[id].name}.`);
    if (!psf) warn.push('No PSF report yet.');
    else if (!psfOk) warn.push(`PSF report is from a different month than the job cards (${jobs.month}): PSF hidden.`);
    const ids = new Set([...Object.keys(jobs.dealers), ...Object.keys(inflow?.dealers || {}), ...Object.keys(psfOk ? psf.dealers : {})]), out = [];
    for (const id of ids) {
      const j = jobs.dealers[id], i = inflow?.dealers[id], p = psf?.dealers[id], ps = psfOk ? p : null;
      const r = { id, name: i?.name || j?.name || p?.name || id, town: i?.town || j?.town || '', dist: i?.dist || '', exec: execName(i?.exec || p?.exec || UNASSIGNED),
        n: j?.n || 0, paid: j?.paid || 0, free: j?.free || 0, open: j?.open || 0, daily: j?.daily || Array(31).fill(0),
        tgt: (yearOk && i?.t[m]) || 0, due: ps?.due || 0, done: ps?.done || 0, dis: ps?.dis || 0, att: ps?.att || 0 };
      if (r.n || r.tgt || r.due) out.push(r);
    }
    out.sort((a, b) => b.n - a.n);
    return { month: jobs.month, lastDay: jobs.lastDay, days: new Date(y, m, 0).getDate(), psfAsOn: psfOk ? psf.asOn : null, warn, rows: out };
  }
  function sum(rs) {
    const s = { n: 0, paid: 0, free: 0, open: 0, tgt: 0, nT: 0, due: 0, done: 0, dis: 0, att: 0, daily: Array(31).fill(0) };
    for (const r of rs) { for (const k of ['n', 'paid', 'free', 'open', 'tgt', 'due', 'done', 'dis', 'att']) s[k] += r[k]; if (r.exec !== UNASSIGNED) s.nT += r.n; r.daily.forEach((v, i) => s.daily[i] += v); }
    s.other = s.n - s.paid - s.free; s.ach = s.tgt ? s.nT / s.tgt : null; s.psf = s.due ? s.done / s.due : null; return s;
  }

  /* AES-256-GCM, key from the passcode. The published file is unreadable without it. */
  const b64 = u => { let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); return btoa(s); };
  const un64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
  async function dkey(pass, salt) {
    const k = await crypto.subtle.importKey('raw', new TextEncoder().encode(pass), 'PBKDF2', false, ['deriveKey']);
    return crypto.subtle.deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: 600000 }, k, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
  }
  /* items = [[object, passcode], ...] -> one file with one locked box each. A passcode opens only its own box. */
  async function encrypt(items) {
    const salt = crypto.getRandomValues(new Uint8Array(16)), boxes = [];
    for (const [obj, pass] of items) {
      const iv = crypto.getRandomValues(new Uint8Array(12));
      const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await dkey(pass, salt), new TextEncoder().encode(JSON.stringify(obj)));
      boxes.push({ iv: b64(iv), data: b64(new Uint8Array(ct)) });
    }
    return { v: 2, salt: b64(salt), boxes };
  }
  async function decrypt(file, pass) {
    const k = await dkey(pass, un64(file.salt));
    for (const b of file.boxes) {
      let pt; try { pt = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: un64(b.iv) }, k, un64(b.data)); } catch { continue; }
      return JSON.parse(new TextDecoder().decode(pt));
    }
    throw Error('Wrong passcode.');
  }
  /* "Name = passcode" lines -> {name: passcode} */
  function parsePasses(text, manager) {
    const out = {}, used = new Set([manager]);
    for (const line of text.split(/\r?\n/)) {
      if (!line.trim()) continue; const i = line.indexOf('='), n = norm(line.slice(0, i)), p = line.slice(i + 1).trim();
      if (i < 1 || !n) throw Error(`Write each line as: Name = passcode. Check "${line.trim().slice(0, 30)}".`);
      if (p.length < 10) throw Error(`The passcode for ${n} needs at least 10 characters.`);
      if (out[n] || used.has(p)) throw Error(`${n}: name or passcode is used twice.`);
      out[n] = p; used.add(p);
    }
    return out;
  }
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  g.Core = { readWorkbook, build, sum, encrypt, decrypt, parsePasses, b64, esc, UNASSIGNED, MON };
})(globalThis);
