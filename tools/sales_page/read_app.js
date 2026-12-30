#!/usr/bin/env node
/* Opens Chi West's own page (index.html as published) with its data exported to a folder, in a headless browser, and writes
   down what its screens show. Nothing is worked out here: every figure is text the app itself put on a screen, or a value
   from the app's own functions (statusOf, sales, forecast, __togo, __comm). It has no network and its database is a copy:
   nothing can be written to Chi West from here.

   node read_app.js PAGE.html CW OUT.json [--shots DIR]     (CW = the folder tools/cw_db.py unpacked) */
const fs = require('fs'), path = require('path'), { chromium } = require('playwright');
const [pageFile, cw, outFile, flag, shots] = process.argv.slice(2);
if (!outFile) { console.error('usage: node read_app.js PAGE.html CW OUT.json [--shots DIR]'); process.exit(2); }

const store = {};
for (const n of ['data', 'actions', 'uploads', 'plans', 'settings', 'outreach']) {
  store[n] = {};
  const d = path.join(cw, n);
  if (!fs.existsSync(d)) { if (['data', 'actions', 'uploads'].includes(n)) { console.error('STOP: ' + d + ' is missing'); process.exit(2); } continue; }
  for (const f of fs.readdirSync(d)) if (f.endsWith('.json')) store[n][f.slice(0, -5)] = JSON.parse(fs.readFileSync(path.join(d, f), 'utf8'));
}
const FONTS = path.join(__dirname, '..', 'site', 'fonts');
const fontCss = [['Barlow Semi Condensed', 'BarlowSC', [500, 600, 700]], ['Source Sans 3', 'SourceSans3', [400, 600, 700]]].map(([fam, f, ws]) =>
  ws.map(w => `@font-face{font-family:"${fam}";font-weight:${w};src:url(data:font/ttf;base64,${fs.readFileSync(path.join(FONTS, `${f}-${w}.ttf`)).toString('base64')})}`).join('')).join('');

(async () => {
  const b = await chromium.launch();
  const ctx = await b.newContext({ viewport: { width: 430, height: 932 }, timezoneId: 'America/Chicago', deviceScaleFactor: 2, serviceWorkers: 'block' });
  const p = await ctx.newPage(), errs = [];
  p.on('pageerror', e => errs.push(String(e)));
  await ctx.route('**/*', r => {
    const u = r.request().url();
    if (u === 'https://chiwest.invalid/') return r.fulfill({ contentType: 'text/html; charset=utf-8', body: fs.readFileSync(pageFile) });
    if (u.startsWith('https://fonts.googleapis.com/')) return r.fulfill({ contentType: 'text/css', body: fontCss });
    return u.startsWith('data:') ? r.continue() : r.abort();
  });
  await p.addInitScript(store => {
    const snap = (id, d) => ({ id, exists: d !== undefined, data: () => d === undefined ? undefined : JSON.parse(JSON.stringify(d)) });
    const q = (n, f) => ({
      where: (k, o, v) => q(n, f.concat([[k, o, v]])), orderBy: () => q(n, f), limit: () => q(n, f),
      rows() { return Object.entries(store[n] || {}).filter(([, d]) => f.every(([k, o, v]) => o === '==' ? d[k] === v : o === 'in' ? v.includes(d[k]) : true)).map(([i, d]) => snap(i, d)); },
      onSnapshot(cb) { setTimeout(() => { const docs = this.rows(); cb({ docs, forEach: x => docs.forEach(x), size: docs.length, empty: !docs.length }); }, 0); return () => {}; },
      async get() { const docs = this.rows(); return { docs, forEach: x => docs.forEach(x), size: docs.length }; },
      doc: id => ({ id, async get() { return snap(id, (store[n] || {})[id]); }, onSnapshot(cb) { setTimeout(() => cb(snap(id, (store[n] || {})[id])), 0); return () => {}; }, async set() {}, async update() {}, async delete() {} })
    });
    window.claude = { use: async k => k === 'db' ? { collection: n => q(n, []) } : null };
  }, store);
  await p.goto('https://chiwest.invalid/');
  await p.waitForFunction('typeof LOADED!=="undefined"&&LOADED&&CASES.length>0', null, { timeout: 30000 });
  await p.waitForTimeout(1200);
  const shot = async n => { if (flag === '--shots') { fs.mkdirSync(shots, { recursive: true }); await p.screenshot({ path: path.join(shots, n + '.png') }); } };
  /* what a panel lists: definition rows and table rows, each cell as its lines */
  await p.evaluate(() => {
    window.__L = e => (e ? e.innerText : '').split(/[\n\t]+/).map(s => s.trim()).filter(Boolean);
    window.__rows = root => ({
      head: [...root.querySelectorAll('.nh-heroN')].flatMap(__L),
      dl: [...root.querySelectorAll('dl')].map(d => [...d.querySelectorAll('dt')].map(t => [__L(t), __L(t.nextElementSibling)])),
      tables: [...root.querySelectorAll('table')].map(t => [...t.querySelectorAll('tr')].map(r => [...r.children].map(__L))),
      text: __L(root)
    });
  });
  const out = { sheets: {} };
  await p.evaluate(() => nav('home')); await p.waitForTimeout(500);
  await shot('home');
  await p.evaluate(() => { const m = document.querySelector('[data-act="nh-accall"]'); if (m) m.click(); }); await p.waitForTimeout(300);
  out.home = await p.evaluate(() => {
    const v = document.getElementById('view'), t = (s, r) => __L((r || v).querySelector(s)), F = forecast(), g = window.__togo, si = shipInfo(), N = window.__homeNums();
    return {
      top: t('.nh-lb')[0], num: t('.nh-num')[0], sub: t('.nh-sub'), ahead: t('.nh-ahead')[0], behind: !!v.querySelector('.nh-ahead.dn'),
      legend: [...v.querySelectorAll('.nh-leg span')].map(e => __L(e)[0]),
      stats: [...v.querySelectorAll('.nh-s4 button')].map(__L),
      pipe: [...v.querySelectorAll('.nh-st')].map(e => { const l = __L(e); return { k: e.dataset.s, n: l[0], lab: l.slice(1, -1).join(' '), d: l[l.length - 1], a: N.by[e.dataset.s].a }; }),
      geo: { target: g.target, inS: g.inS, sub: g.sub, po: g.po, dn: F.down, up: F.up, day: si.pct },
      accts: [...v.querySelectorAll('.nh-acc')].map(e => { const l = __L(e); return { n: l[0], d: l[l.length - 1], cls: e.querySelector('.nh-d').className, bars: [...e.querySelectorAll('.nh-sp i')].map(i => parseFloat(i.style.height) || 0) }; }),
      bad: window.__nhBad || []
    };
  });
  for (const [k, a] of [['booked', 'nh-booked'], ['togo', 'togosheet'], ['comm', 'commsheet'], ['pace', 'pacesheet'], ['year', 'nh-year']]) {
    await p.evaluate(a => document.querySelector(`#view [data-act="${a}"]`).click(), a); await p.waitForTimeout(400);
    out.sheets[k] = await p.evaluate(() => __rows(document.querySelector('#layer .sheet-b') || document.getElementById('layer')));
    await shot('sheet-' + k);
    await p.evaluate(() => closeLayer()); await p.waitForTimeout(350);
  }
  out.nums = await p.evaluate(() => ({ togo: window.__togo, comm: { comm: __comm.comm, base: __comm.base, rate: __comm.rate, by: __comm.by }, sales: sales() }));
  /* the case lists behind the pipeline boxes, exactly as the app sorts cases into them */
  await p.evaluate(() => { UI.copen = { needspo: true, check: true, submitted: true, subearlier: true }; UI.cper = PERIOD.id; UI.cq = ''; nav('tracker'); sub('tracker', 'cases'); }); await p.waitForTimeout(500);
  await shot('cases');
  out.cases = await p.evaluate(() => {
    const raw = {}; ((DATA.cases || {}).cases || []).forEach(c => raw[c.id] = c);
    const inP = c => (c.period || periodOf(c.date)) === PERIOD.id || !!c.tbd;
    const L = CASES.filter(c => inP(c) || ['ready', 'needspo', 'check', 'submitted'].includes(statusOf(c))).map(c => {
      const r = raw[c.id] || {}, m = String(c.match || r.match || '');
      return { id: c.id, st: statusOf(c), cur: inP(c), date: c.date, ini: c.ini || '', acct: sh(c.acct), prov: r.surgeon || c.prov || '', prod: c.prodFull || r.product || c.product || '', size: c.size || '', qty: c.qty || 1,
        price: c.price || 0, po: c.po || '', poDate: r.poDate || '', lots: c.lots || [], aid: c.aid || r.alx || '', match: m, look: lookLabel(c) || '', flags: r.flags || [], tbd: !!c.tbd,
        files: (c.files || r.files || []).map(f => ({ f: f.f || f.name || '', kind: f.kind || '' })), inapp: !!(c.inapp || c.inappUp || String(c.id).startsWith('q-')), vj: /^VERSAJET/i.test(c.prodFull || c.product || '') };
    });
    const rows = [...document.querySelectorAll('#view .ts-r')].map(e => ({ id: e.dataset.id, why: (__L(e.querySelector('.why'))[0] || ''), p: __L(e.querySelector('.p'))[0] }));
    return { hero: __L(document.querySelector('#view .ts-hero')), secs: [...document.querySelectorAll('#view .ts-sec')].map(e => [e.dataset.k, ...__L(e)]), rows, L };
  });
  const open = async s => { await p.evaluate(s => sub('tracker', s), s); await p.waitForFunction(() => { const h = document.getElementById('tt-host'); return h && h.shadowRoot && h.shadowRoot.querySelector('.card'); }, null, { timeout: 8000 }); await p.waitForTimeout(400); };
  const R = 'document.getElementById("tt-host").shadowRoot', S = 'document.getElementById("tt-layer").shadowRoot';
  const card = `(() => { const r=${R}; return {cards:[...r.querySelectorAll('.card')].filter(c=>c.offsetParent!==null).map(c=>({id:c.id||'',l:__L(c),big:__L(c.querySelector('.big')).join(' '),sub:__L(c.querySelector('.sub')).join(' '),chip:__L(c.querySelector('.chipx'))[0]||'',tick:c.querySelector('.tick')?[__L(c.querySelector('.tick')).join(' '),c.querySelector('.tick').style.left]:null,
    bar:[...c.querySelectorAll('.rbar i')].map(i=>[i.className,i.style.width]),cells:[...c.querySelectorAll('.leg>div,.facts>div,.stat3>div,.mvg button')].map(d=>({k:__L(d.querySelector('.k')).join(' '),v:__L(d.querySelector('.v')).join(' '),s:__L(d.querySelector('.s')).join(' '),c:/bad/.test((d.querySelector('.v')||{}).className+(d.querySelector('.s')||{}).className)?'bad':/good/.test((d.querySelector('.s')||{}).className)?'good':''})),
    mv:[...c.querySelectorAll('.mvbar i')].map(i=>[parseFloat(i.style.flex)||0,i.style.background]),rows:[...c.querySelectorAll('.rowtop')].map(__L)}))};})()`;
  const lens = async k => { await p.evaluate(([r, k]) => { const R = eval(r); R.querySelector(`[data-tt$="lens"][data-k="${k}"]`).click(); [...R.querySelectorAll('[data-tt="more"]')].forEach(x => x.click()); }, [R, k]); await p.waitForTimeout(120); };
  await open('projections'); await shot('projections');
  out.proj = await p.evaluate(card);
  await lens('swing');
  out.proj.swing = await p.evaluate(r => { const R = eval(r); return { head: __L(R.querySelector('#plist .grp')), rows: [...R.querySelectorAll('#plist .it')].map(__L) }; }, R);
  await lens('acct'); await shot('projections-accounts');
  out.proj.acct = await p.evaluate(r => { const R = eval(r); return { rows: [...R.querySelectorAll('#plist .it')].map(__L), foot: __L(R.querySelector('#plist .foot')) }; }, R);
  await lens('pat');
  out.proj.pat = await p.evaluate(r => { const R = eval(r), out = []; [...R.querySelector('#plist').children].forEach(e => { if (e.classList.contains('grp')) out.push({ g: __L(e), items: [] }); else if (e.classList.contains('it')) out[out.length - 1].items.push({ id: e.dataset.id || '', grp: e.dataset.g || '', l: __L(e), ini: __L(e.querySelector('.ini'))[0], what: __L(e.querySelector('.what'))[0] || '', amt: __L(e.querySelector('.amt'))[0], l2: __L(e.querySelector('.l2')).join(' ') }); }); return out; }, R);
  for (const g of out.proj.pat) for (const it of g.items) {
    if (it.grp === 'zero') continue;  /* a list of patients with nothing projected: not on this page */
    await p.evaluate(([r, id, grp]) => { eval(r).querySelector(id ? `#plist [data-tt="item"][data-id="${id}"]` : `#plist [data-tt="grp"][data-g="${grp}"]`).click(); }, [R, it.id, it.grp]); await p.waitForTimeout(60);
    it.sheet = await p.evaluate(s => { const S = eval(s), b = S.querySelector('#sh-b'); return { two: [...b.querySelectorAll('.two>div')].map(__L), kv: [...b.querySelectorAll('dl.kv dt')].map(t => [__L(t)[0], __L(t.nextElementSibling)]), items: [...b.querySelectorAll('.it')].map(e => ({ ini: __L(e.querySelector('.ini'))[0], what: __L(e.querySelector('.what'))[0], amt: __L(e.querySelector('.amt'))[0], l2: __L(e.querySelector('.l2')).join(' ') })) }; }, S);
    await p.evaluate(s => eval(s).querySelector('[data-tt="close"]').click(), S); await p.waitForTimeout(280);
  }
  out.email = await p.evaluate(() => { const t = projEmailText(); return typeof t === 'string' ? t : (t && (t.text || t.body)) || ''; });
  await open('year'); await shot('year');
  out.year = await p.evaluate(card);
  out.year.months = await p.evaluate(r => { const R = eval(r), n = R.querySelectorAll('#ycols .col').length, out = []; for (let i = 0; i < n; i++) { const c = R.querySelectorAll('#ycols .col')[i], bars = [...c.querySelectorAll('i')].map(x => [x.className, x.style.height]), t = c.querySelector('.t').style.bottom; c.click(); out.push({ bars, t, a: __L(R.querySelector('#yread .a')).join(' '), b: __L(R.querySelector('#yread .b')).join(' ') }); } return out; }, R);
  /* By quarter (AJ 12/29): the card's two tables as shown */
  out.year.qtr = await p.evaluate(r => { const c = eval(r).querySelector('#yqtr'); return c ? { note: __L(c.querySelector('.qn'))[0], t: [...c.querySelectorAll('table')].map(t => ({ k: t.dataset.q, lab: __L(t.previousElementSibling)[0], rows: [...t.querySelectorAll('tbody tr')].map(x => [...x.children].map(d => __L(d)[0] || '')) })) } : null; }, R);
  for (const k of ['pay', 'acct', 'prod']) {
    await lens(k); if (k !== 'pay') await shot('year-' + k);
    out.year[k] = await p.evaluate(r => { const l = eval(r).querySelector('#ylist'); return { rows: [...l.querySelectorAll('.pay,.it')].map(e => ({ l: __L(e), cls: e.className, mini: [...e.querySelectorAll('.mini i,.mini u')].map(i => [i.className || i.tagName, i.style.height]) })), stk: [...l.querySelectorAll('.stk')].map(e => ({ l: __L(e), w: e.querySelector('.b').style.width, seg: [...e.querySelectorAll('.b i')].map(i => i.style.width) })), table: [...l.querySelectorAll('table tr')].map(r => [...r.children].map(__L)), foot: __L(l.querySelector('.foot')), text: __L(l) }; }, R);
  }
  out.core = store.data.core; out.now = await p.evaluate(() => { const d = new Date(), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}T${z(d.getHours())}:${z(d.getMinutes())}`; });
  out.errors = errs;
  fs.writeFileSync(outFile, JSON.stringify(out, null, 1));
  await b.close();
  if (errs.length) { console.error('STOP: the app reported errors:\n' + errs.join('\n')); process.exit(2); }
})().catch(e => { console.error('STOP: ' + (e && e.stack || e)); process.exit(2); });
