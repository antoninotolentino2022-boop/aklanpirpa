/* =====================================================================
   PIRPA ONE-ENCODE — app screens (School · District · Division · Setup)
   ===================================================================== */
{
  const P = window.PIRPA, Store = P.Store, n = P.num;
  const $ = s => document.querySelector(s);
  const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const fmt = v => (+v || 0).toLocaleString('en-PH');
  const S = { quarter: P.CURRENT, rec: null, prev: null, step: 'start', list: [], district: null, school: null, photos: [], profile: null, drec: null, timer: null, ptimer: null, poll: null, editingFor: null };

  /* ---------- lazy libraries (bundled in /vendor so no CDN is needed) ---------- */
  const LIBS = { xlsx: ['vendor/xlsx.full.min.js', 'XLSX'], exceljs: ['vendor/exceljs.min.js', 'ExcelJS'], pptx: ['vendor/pptxgen.bundle.js', 'PptxGenJS'], docx: ['vendor/docx.umd.js', 'docx'], zip: ['vendor/jszip.min.js', 'JSZip'] };
  const loading = {};
  function need(...names) {
    return Promise.all(names.map(nm => {
      const [src, glob] = LIBS[nm]; if (window[glob]) return Promise.resolve();
      return loading[nm] = loading[nm] || new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => rej(new Error('Could not load ' + src)); document.head.appendChild(s); });
    }));
  }
  /* ---------- downloads: claude.ai capability when hosted there, plain download elsewhere ---------- */
  let dl = null;
  if (window.claude && window.claude.use) window.claude.use('downloads').then(d => { dl = d; }).catch(() => { });
  /* the file's real type, so phones (Android especially) save .pptx/.docx/.xlsx as themselves and not as .zip */
  const MIME = { pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', pdf: 'application/pdf', zip: 'application/zip', json: 'application/json' };
  async function saveBlob(name, blob) {
    const type = MIME[(name.split('.').pop() || '').toLowerCase()];
    if (type && blob.type !== type) blob = new Blob([blob], { type });
    if (dl) { try { await dl.save({ filename: name, data: blob }); toast('Saved ' + name); return; } catch (e) { if (e && e.code === 'declined') return; if (e && !['unavailable', 'not_granted', 'capability_disabled', 'capability_removed', 'host_unavailable'].includes(e.code)) { toast('Could not save: ' + (e.message || e.code), true); return; } } }
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); toast('Downloaded ' + name);
  }
  function toast(msg, bad) { const t = $('#toast'); t.textContent = msg; t.className = 'toast show' + (bad ? ' bad' : ''); clearTimeout(t._t); t._t = setTimeout(() => t.className = 'toast', 3800); }
  async function busy(label, fn) { const o = $('#busy'); o.querySelector('span').textContent = label; o.hidden = false; try { return await fn(); } catch (e) { console.error(e); toast(e.message || String(e), true); } finally { o.hidden = true; } }

  /* ---------- assets for the deck ---------- */
  let assets = null;
  async function getAssets() {
    if (assets) return assets; assets = {};
    for (const k of ['title', 'section', 'content', 'thanks']) { try { const b = await (await fetch('img/bg_' + k + '.jpg')).blob(); assets[k] = await new Promise(r => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(b); }); } catch (e) { } }
    return assets;
  }
  /* ---------- photos for a district deck: pulled from every school, picked by importance so the deck isn't flooded ---------- */
  async function districtPhotos(rows, quarter) {
    const withRec = rows.filter(r => r.rec);
    const perSchool = (await Promise.all(withRec.map(async r => {
      try {
        const ph = await Store.getPhotos(r.s.id, quarter);
        return ph.filter(p => p && p.data).map(p => ({ data: p.data, caption: p.caption || '', _school: r.s.name, _rank: (r.rec.status === 'validated' ? 2 : r.rec.status === 'submitted' ? 1 : 0) + (p.caption && p.caption.trim() ? 0.5 : 0) }));
      } catch (e) { return []; }
    }))).filter(list => list.length);
    // round-robin across schools (most "important" school in each round first) so one school can't crowd out the rest
    const order = []; let round = 0;
    while (order.length < 12 && perSchool.some(list => list.length > round)) {
      perSchool.map(list => list[round]).filter(Boolean).sort((a, b) => b._rank - a._rank).forEach(p => { if (order.length < 12) order.push(p); });
      round++;
    }
    return order.map(p => ({ data: p.data, caption: [p._school, p.caption].filter(Boolean).join(' — ') }));
  }
  const templateCache = {};
  async function getTemplate(qid) {
    const prof = P.PROFILES[qid]; if (!prof.template) throw new Error(`No official template is set for ${prof.label}. Division: add it in Quarter setup.`);
    if (templateCache[qid]) return templateCache[qid].slice(0);
    if (prof.templateScript && !(window.PIRPA_TEMPLATES || {})[qid]) await new Promise(res => { const s = document.createElement('script'); s.src = prof.templateScript; s.onload = res; s.onerror = res; document.head.appendChild(s); });
    const b64 = (window.PIRPA_TEMPLATES || {})[qid];
    if (b64) { const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); templateCache[qid] = u.buffer; return u.buffer.slice(0); }
    const r = await fetch(prof.template); if (!r.ok) throw new Error('Template file not found: ' + prof.template);
    templateCache[qid] = await r.arrayBuffer(); return templateCache[qid].slice(0);
  }

  /* ---------- file names ---------- */
  const tag = rec => `${rec.schoolId}_${rec.school.replace(/[^A-Z0-9]+/gi, '')}`;
  const qtag = qid => `Q${P.PROFILES[qid].q}-${P.PROFILES[qid].year}`;

  /* ================================================================ HEADER */
  function header() {
    const s = Store.session; const mode = Store.mode; const pend = Store.pending();
    $('#hdr-q').innerHTML = Object.entries(P.PROFILES).map(([k, p]) => `<option value="${k}" ${k === S.quarter ? 'selected' : ''}>${esc(p.label)}</option>`).join('');
    $('#hdr-mode').className = 'pill ' + mode; $('#hdr-mode').textContent = mode === 'demo' ? 'Demo mode · saved in this browser' : mode === 'online' ? (pend ? `Online · ${pend} to sync` : 'Online · synced') : `Offline · ${pend} saved on this device`;
    $('#hdr-user').textContent = s ? s.name : ''; $('#hdr-out').hidden = !s; $('#hdr-acc').hidden = !s || s.role === 'viewer';
  }

  /* ================================================================ LOGIN */
  async function viewLogin() {
    stopPoll(); const r = Store.mode === 'demo' ? Store.roster() : await Store.loadPublicRoster(); const districts = Array.from(new Set(r.map(x => x.district).concat(Store.districts())));
    $('#main').innerHTML = `
    <section class="login">
      <div class="login-card">
        <h1>One encode. Every PIRPA file.</h1>
        <p class="lead">Schools encode or upload their PIRPA Excel once. The quarterly accomplishment Excel, PIRPA/MEA presentation, M&amp;E tool, validation checklist and post-PIRPA report are generated from it, and the district and division see the same data as it comes in.</p>
        <div class="roles" role="tablist">
          ${['school', 'district', 'division'].map((k, i) => `<button role="tab" class="role ${i === 0 ? 'on' : ''}" data-role="${k}">${{ school: 'School', district: 'District', division: 'Division' }[k]}</button>`).join('')}
        </div>
        <form id="login-form" class="stack-form">
          <label id="l-school">School ID or name<input id="l-sid" list="l-schools" autocomplete="off" name="pirpa-school" placeholder="Type your School ID, e.g. 114919" value="${Store.mode === 'demo' ? '114919 – Camanci Sur Elementary School' : esc(localStorage.getItem('pirpa:lastid') || '')}"><datalist id="l-schools">${r.map(s => `<option value="${esc(s.id + ' – ' + s.full)}"></option>`).join('')}</datalist></label>
          <label id="l-dist" hidden>District<select id="l-did">${districts.map(d => `<option>${esc(d)}</option>`).join('')}</select></label>
          <label id="l-div" hidden>Admin ID<input id="l-divid" autocomplete="off" value="AKLAN"></label>
          <label ${Store.mode === 'demo' ? 'hidden' : ''}>PIN / access code<input id="l-pin" type="password" autocomplete="one-time-code" inputmode="numeric" maxlength="6" placeholder="6-digit PIN"></label>
          <button class="btn primary big" type="submit">Sign in</button>
          ${Store.mode === 'demo' ? '<p class="note">Demo mode: no PIN needed, and data stays in this browser. Camanci Sur ES already has its real 3rd-quarter data loaded so you can see the quarter-to-quarter comparison.</p>' : ''}
        </form>
      </div>
      <aside class="how">
        <h2>How it works</h2>
        <ol class="flow">
          <li><b>School</b> uploads last quarter's or this quarter's PIRPA Excel, or encodes in the form. Saved as you type.</li>
          <li><b>Generated</b>: Quarterly Accomplishment (official Excel template), PIRPA/MEA presentation, M&amp;E tool, validation checklist, post-PIRPA report.</li>
          <li><b>District</b> sees every school's status live, validates, and downloads the consolidated district template and district presentation.</li>
          <li><b>Division</b> sees all districts and every school's data, ready for the Division PIRPA.</li>
        </ol>
        <div class="share small"><img src="img/qr.png" alt="QR code to open PIRPA One-Encode" onerror="this.parentNode.remove()"><div><b>Share with schools</b><span class="big-link">${esc(((window.PIRPA_CONFIG || {}).shortUrl || '').replace(/^https?:\/\//, ''))}</span><a href="#help">Step-by-step guide →</a></div></div>
        <div class="fallback"><b>If the system is down:</b> nothing is locked in. Every output is the official template file. Schools download their files and upload them to the usual link, and the district can drop those Excel files into the district page to consolidate them.</div>
      </aside>
    </section>`;
    let role = 'school';
    $('#main').querySelectorAll('.role').forEach(b => b.onclick = () => { role = b.dataset.role; $('#main').querySelectorAll('.role').forEach(x => x.classList.toggle('on', x === b)); $('#l-school').hidden = role !== 'school'; $('#l-dist').hidden = role !== 'district'; $('#l-div').hidden = role !== 'division'; });
    $('#login-form').onsubmit = e => { e.preventDefault(); busy('Signing in…', async () => { const raw = $('#l-sid').value.trim(); const hit = r.find(x => raw.startsWith(x.id) || P.sameSchool(raw, x.full) || P.sameSchool(raw, x.name)); if (role === 'school' && !hit) throw new Error('School not found. Type your 6-digit School ID.'); if (hit) try { localStorage.setItem('pirpa:lastid', hit.id + ' – ' + hit.full); } catch (e) { }
        const id = role === 'school' ? hit.id : role === 'district' ? $('#l-did').value : ($('#l-divid').value.trim() || 'AKLAN').toUpperCase(); await Store.login({ role, id, pin: $('#l-pin').value }); route(); }); };
  }

  /* ================================================================ SCHOOL */
  async function loadSchool(schoolId) {
    const s = Store.roster().find(x => x.id === schoolId); S.school = s;
    let rec = await Store.getRecord(schoolId, S.quarter);
    if (!rec) rec = P.blankRecord(s, S.quarter);
    const prof = P.PROFILES[S.quarter];
    S.prev = prof.compareWith ? await Store.getRecord(schoolId, prof.compareWith) : null;
    // carry stable details from last quarter so nobody retypes them
    if (S.prev && !rec.people.head) { rec.people = Object.assign({}, S.prev.people); rec.conduct.venue = rec.conduct.venue || S.prev.conduct.venue; }
    S.profile = await Store.getProfile(schoolId);
    const pf = S.profile;
    if (!rec.people.head && pf.head) { rec.people.head = pf.head; rec.people.headPos = pf.headPos || rec.people.headPos; }
    if (!rec.people.psds && pf.psds) { rec.people.psds = pf.psds; rec.people.psdsPos = pf.psdsPos || rec.people.psdsPos; }
    if (!rec.conduct.venue || rec.conduct.venue === s.full) rec.conduct.venue = pf.venue || rec.conduct.venue;
    S.rec = rec; S.photos = (await Store.getPhotos(schoolId, S.quarter)).map((p, i) => typeof p === 'string' ? { data: p, caption: (rec.captions || [])[i] || '' } : p);
  }
  function savePhotos() {
    S.rec.captions = S.photos.map(p => p.caption || ''); scheduleSave();
    clearTimeout(S.ptimer2); S.ptimer2 = setTimeout(() => Store.savePhotos(S.rec, S.photos).catch(e => toast('Photos not saved: ' + e.message, true)), 2500);
  }
  const photosForOut = () => S.photos.map(p => ({ data: p.data, caption: p.caption || '' }));
  const outOpts = (extra) => Object.assign({ photos: photosForOut(), logo: (S.profile || {}).logo || null, profile: S.profile }, extra || {});
  const checksFor = (rec, prev, profile) => P.runChecks(rec, { prev, profile, roster: Store.roster() });

  function readOnly() { const s = Store.session; return s.role === 'division' || ((s.role === 'district' || s.role === 'super') && !S.editingFor); }

  const STEPS = [['profile', 'School profile'], ['start', 'Start & details'], ['kpi', 'Performance indicators'], ['narr', 'Accomplishments & narrative'], ['photos', 'Photos & captions'], ['gen', 'Check, generate & submit']];
  function viewSchool() {
    const rec = S.rec, prof = P.PROFILES[S.quarter], comp = P.completeness(rec);
    const kpiDone = comp.items.filter(i => i.key.startsWith('kpi:')), secDone = comp.items.filter(i => i.key.startsWith('sec:'));
    const chk = checksFor(rec, S.prev, S.profile), nErr = chk.filter(c => c.level === 'error').length;
    const stepState = { profile: !!(S.profile && (S.profile.address || S.profile.logo || (S.profile.staff || []).length)), start: comp.items.find(i => i.key === 'people').done, kpi: kpiDone.every(i => i.done), narr: secDone.every(i => i.done || i.optional), photos: S.photos.length > 0, gen: rec.status !== 'draft' && !nErr };
    const back = Store.session.role !== 'school' ? `<button class="btn ghost" id="back">← Back to ${Store.session.role === 'district' ? 'district' : 'division'}</button>` : '';
    $('#main').innerHTML = `
      <div class="school-top">
        <div>${back}<h1>${esc(rec.schoolFull)}</h1><p class="sub">${esc(prof.label)} · District of ${esc(rec.district)} · School ID ${esc(rec.schoolId)} · <span class="st st-${rec.status}">${statusLabel(rec.status)}</span>${rec.source && rec.source.startsWith('imported') ? ' · from Excel' : ''}</p></div>
        ${comp.ready ? `<div class="meter ready" title="All required parts are in. Optional parts can stay blank."><div class="meter-num">Ready ✓</div><div class="meter-l">files can be downloaded</div></div>` : `<div class="meter" title="${comp.done} of ${comp.total} required parts done. You can download anytime; blank parts stay blank."><div class="meter-num">${comp.pct}%</div><div class="bar"><i style="width:${comp.pct}%"></i></div><div class="meter-l">of required parts</div></div>`}
      </div>
      ${readOnly() ? '<div class="banner">View only. ' + ((Store.session.role === 'district' || Store.session.role === 'super') ? '<button class="btn small" id="edit-for">Encode on behalf of this school</button>' : '') + '</div>' : ''}
      <div class="ws">
        <nav class="steps">${STEPS.map(([k, l], i) => `<button class="step ${S.step === k ? 'on' : ''} ${stepState[k] ? 'done' : ''}" data-step="${k}"><span class="num">${stepState[k] ? '✓' : i + 1}</span>${l}${k === 'gen' && chk.length ? `<span class="badge ${nErr ? 'err' : ''}" title="${nErr} to fix, ${chk.length - nErr} to review">${chk.length}</span>` : ''}</button>`).join('')}
          <div class="saved" id="saved">${rec.updated ? 'Last saved ' + new Date(rec.updated).toLocaleString('en-PH') : 'Not saved yet'}</div></nav>
        <div class="panel" id="panel"></div>
      </div>`;
    $('#main').querySelectorAll('.step').forEach(b => b.onclick = () => { S.step = b.dataset.step; viewSchool(); window.scrollTo(0, 0); });
    if ($('#back')) $('#back').onclick = () => { S.editingFor = null; route(); };
    if ($('#edit-for')) $('#edit-for').onclick = () => { S.editingFor = S.rec.schoolId; viewSchool(); };
    ({ profile: stepProfile, start: stepStart, kpi: stepKpi, narr: stepNarr, photos: stepPhotos, gen: stepGen })[S.step]();
    const ro = readOnly(); $('#panel').querySelectorAll('input,textarea,select').forEach(el => { if (ro && !el.dataset.ok) el.disabled = true; });
    $('#panel').addEventListener('input', onInput); $('#panel').addEventListener('change', onInput);
  }
  const statusLabel = s => ({ draft: 'Draft', submitted: 'Submitted to district', validated: 'Validated by district', returned: 'Returned for revision' }[s] || s);

  function onInput(e) {
    const el = e.target; if (!el.dataset) return; const rec = S.rec; const d = el.dataset;
    let v = el.type === 'checkbox' ? el.checked : el.value;
    if (d.k) { const o = rec.kpi[d.k] = rec.kpi[d.k] || {}; if (P.TEXT_KEYS[d.f]) o[d.f] = v; else o[d.f] = v === '' ? '' : Math.max(0, +v); refreshTotals(el); }
    else if (d.n) { const o = rec.notes[d.n] = rec.notes[d.n] || {}; o[d.f] = v; }
    else if (d.s) { const list = rec.sections[d.s] = rec.sections[d.s] || []; list[+d.i] = list[+d.i] || {}; list[+d.i][d.f] = v; }
    else if (d.o) { rec[d.o][d.f] = v; }
    else if (d.p) { S.profile[d.p] = v; return scheduleProfile(); }
    else if (d.st) { (S.profile.staff[+d.st] = S.profile.staff[+d.st] || {})[d.f] = v; return scheduleProfile(); }
    else if (d.cap) { S.photos[+d.cap].caption = v; return savePhotos(); }
    else return;
    scheduleSave();
  }
  function scheduleProfile() { const el = $('#saved'); if (el) el.textContent = 'Saving profile…'; clearTimeout(S.ptimer); S.ptimer = setTimeout(async () => { try { const r = await Store.saveProfile(S.profile); const e2 = $('#saved'); if (e2) e2.textContent = r.where === 'server' ? 'Profile saved ✓' : 'Profile saved on this device ✓'; } catch (e) { toast('Profile not saved: ' + e.message, true); } }, 900); }
  // every change is kept on this device at once; the server copy follows after a short pause in typing.
  // Marking the record unsynced here (before the server call ever fires) is what stops a reopen —
  // on this device or another — from fetching an older server copy and clobbering what was just typed.
  function scheduleSave() { $('#saved').textContent = 'Saving…'; S.rec.synced = false; try { localStorage.setItem(`pirpa:rec:${S.rec.schoolId}:${S.rec.quarter}`, JSON.stringify(S.rec)); } catch (e) { } clearTimeout(S.timer); S.timer = setTimeout(doSave, Store.mode === 'demo' ? 600 : 4000); }
  window.addEventListener('beforeunload', () => { if (S.timer && S.rec) { clearTimeout(S.timer); doSave(); } });
  async function doSave() {
    try { const r = await Store.saveRecord(S.rec); const el = $('#saved'); if (el) el.textContent = r.where === 'server' ? 'Saved to server ✓ ' + new Date().toLocaleTimeString('en-PH') : (Store.mode === 'demo' ? 'Saved in this browser ✓' : 'Saved on this device — will sync when online'); header(); }
    catch (e) { const el = $('#saved'); if (el) el.textContent = 'Not saved: ' + e.message; }
  }
  function refreshTotals(el) {
    const row = el.closest('tr'); if (!row) return;
    const t = row.querySelector('.tot'); if (t) t.textContent = fmt(Array.from(row.querySelectorAll('input[type=number]')).reduce((a, i) => a + n(i.value), 0));
  }

  /* ----- step 0: school profile (kept for all quarters) ----- */
  function stepProfile() {
    const p = S.profile; p.staff = p.staff || [];
    $('#panel').innerHTML = `<h2>School profile</h2><p class="note">Filled once and used every quarter: the logo appears on the presentation and documents, and names and staff counts go into the narratives and data checks.</p>
      <div class="logo-row"><div class="logo-box">${p.logo ? `<img src="${p.logo}" alt="School logo">` : '<span>No logo</span>'}</div>
        <div><label class="drop small-drop"><b>${p.logo ? 'Change' : 'Upload'} school logo</b> (PNG or JPG)<input type="file" id="logo" accept="image/*" hidden></label>${p.logo ? '<button class="btn small ghost" id="nologo">Remove logo</button>' : ''}</div></div>
      <div class="grid2">
        <label>School address<input data-p="address" value="${esc(p.address)}" placeholder="e.g. Camanci Sur, Numancia, Aklan"></label>
        <label>School email<input type="email" data-p="email" value="${esc(p.email)}" placeholder="schoolid@deped.gov.ph"></label>
        <label>Contact number<input data-p="contact" value="${esc(p.contact)}"></label>
        <label>Usual PIRPA venue<input data-p="venue" value="${esc(p.venue)}" placeholder="e.g. Principal's Office"></label>
        <label>School Head<input data-p="head" value="${esc(p.head)}"></label><label>Position<input data-p="headPos" value="${esc(p.headPos || 'School Head')}"></label>
        <label>PSDS<input data-p="psds" value="${esc(p.psds)}"></label><label>Position<input data-p="psdsPos" value="${esc(p.psdsPos || 'Public Schools District Supervisor')}"></label>
      </div>
      <h3>Personnel</h3><p class="hint">Used to check LAC, training and participant numbers. Fastest: copy the names, positions and sex columns from your Excel list and paste them below.</p>
      <textarea id="paste-staff" rows="2" placeholder="Paste rows here: Name [Tab] Position [Tab] M/F" data-ok="1"></textarea>
      <div class="scroll"><table class="edit"><thead><tr><th>Name</th><th>Position</th><th>Sex</th><th></th></tr></thead><tbody>
      ${p.staff.map((x, i) => `<tr><td><input data-st="${i}" data-f="name" value="${esc(x.name)}"></td><td><input data-st="${i}" data-f="pos" value="${esc(x.pos)}"></td><td><select data-st="${i}" data-f="sex"><option></option><option ${x.sex === 'M' ? 'selected' : ''}>M</option><option ${x.sex === 'F' ? 'selected' : ''}>F</option></select></td><td><button class="x" data-sdel="${i}" aria-label="Remove">×</button></td></tr>`).join('')}
      </tbody></table></div><button class="btn small" id="addstaff">+ Add person</button>
      <p class="note">${p.staff.length} personnel · ${p.staff.filter(x => /teacher|master|kinder|sped/i.test(x.pos || '')).length} teachers</p>
      <div class="next"><button class="btn primary" data-go="start">Next: Start & details →</button></div>`;
    wireNext();
    $('#logo').onchange = async e => { const f = e.target.files[0]; if (!f) return; p.logo = await shrink(f, 360, 'image/png'); scheduleProfile(); viewSchool(); };
    if ($('#nologo')) $('#nologo').onclick = () => { p.logo = ''; scheduleProfile(); viewSchool(); };
    $('#addstaff').onclick = () => { p.staff.push({ name: '', pos: '', sex: '' }); scheduleProfile(); viewSchool(); };
    $('#panel').querySelectorAll('[data-sdel]').forEach(b => b.onclick = () => { p.staff.splice(+b.dataset.sdel, 1); scheduleProfile(); viewSchool(); });
    $('#paste-staff').onpaste = e => { setTimeout(() => { const rows = e.target.value.split(/\r?\n/).map(l => l.split(/\t|\s{2,}|,(?=\s*\S)/).map(x => x.trim())).filter(r => r[0]); rows.forEach(r => p.staff.push({ name: r[0], pos: r[1] || '', sex: /^f/i.test(r[2] || '') ? 'F' : /^m/i.test(r[2] || '') ? 'M' : '' })); toast(rows.length + ' personnel added'); scheduleProfile(); viewSchool(); }, 30); };
  }

  /* ----- step 1: start ----- */
  function stepStart() {
    const rec = S.rec, prof = P.PROFILES[S.quarter], c = rec.conduct, p = rec.people;
    const prevNote = S.prev ? `<p class="note">${esc(P.PROFILES[prof.compareWith].label)} data found for this school — it will be used for the quarter-to-quarter comparison the division asks for.</p>` : '';
    $('#panel').innerHTML = `
      <h2>Start: upload your Excel, or encode</h2>
      <div class="drop" id="drop" tabindex="0"><b>Drop your PIRPA Excel file here</b> or <label class="link">choose a file<input type="file" id="xfile" accept=".xlsx,.xls,.xlsm" hidden data-ok="1"></label><br><span>Any quarter's school file works (e.g. last quarter's file to start from, or this quarter's template already filled up). Numbers, characterization notes, highlights, issues and insights are read automatically. You can correct anything after.</span></div>
      ${prevNote}
      <div id="imp-log"></div>
      ${rec.source && rec.source.startsWith('imported') ? `<div class="ready-box"><b>✓ Your Excel is in. Your files are ready.</b><span>Everything was read from ${esc(rec.source.replace('imported: ', ''))}. Download now, or look over the steps first; nothing else is required.</span><button class="btn primary" data-go="gen">Download my files →</button></div>` : ''}
      <h3>School PIRPA/MEA conduct <span class="opt">optional · your Excel can't hold this</span></h3>
      <div class="grid3">
        <label>Date of School PIRPA<input type="date" data-o="conduct" data-f="date" value="${esc(c.date)}"></label>
        <label>Venue<input data-o="conduct" data-f="venue" value="${esc(c.venue)}"></label>
        <label>No. of participants<input type="number" min="0" data-o="conduct" data-f="participants" value="${esc(c.participants)}"></label>
        <label>Mode of delivery<select data-o="conduct" data-f="mode">${['Face-to-face', 'Online', 'Blended'].map(m => `<option ${c.mode === m ? 'selected' : ''}>${m}</option>`).join('')}</select></label>
      </div>
      <div class="checks">
        ${[['memo', 'School memo on PIRPA issued (purpose, expected outputs, committee)'], ['minutes', 'Minutes of the School PIRPA prepared'], ['wfpAdjusted', 'WFP/AIP adjusted after PIRPA'], ['pmis', 'PMIS accomplishment harvested (if applicable)']].map(([f, l]) => `<label class="chk"><input type="checkbox" data-o="conduct" data-f="${f}" ${c[f] ? 'checked' : ''}> ${l}</label>`).join('')}
      </div>
      <h3>Signatories</h3>
      <div class="grid2">
        <label>School Head (Prepared by)<input data-o="people" data-f="head" value="${esc(p.head)}" placeholder="e.g. ANTONIÑO F. TOLENTINO"></label>
        <label>Position<input data-o="people" data-f="headPos" value="${esc(p.headPos)}"></label>
        <label>PSDS (Noted by / Monitor)<input data-o="people" data-f="psds" value="${esc(p.psds)}"></label>
        <label>Position<input data-o="people" data-f="psdsPos" value="${esc(p.psdsPos)}"></label>
        <label>Post-PIRPA report prepared by<input data-o="people" data-f="preparer" value="${esc(p.preparer)}" placeholder="Leave blank to use the School Head"></label>
        <label>Position<input data-o="people" data-f="preparerPos" value="${esc(p.preparerPos)}"></label>
      </div>
      <div class="next"><button class="btn primary" data-go="kpi">Next: Performance indicators →</button></div>`;
    wireNext(); wireImport();
  }
  function wireNext() { $('#panel').querySelectorAll('[data-go]').forEach(b => b.onclick = () => { S.step = b.dataset.go; viewSchool(); window.scrollTo(0, 0); }); }
  function wireImport() {
    const inp = $('#xfile'), drop = $('#drop'); if (!inp) return;
    const go = f => busy('Reading ' + f.name + '…', async () => {
      await need('xlsx'); const buf = new Uint8Array(await f.arrayBuffer());
      const res = P.importWorkbook(buf, { school: S.school });
      const got = res.schools[S.school.name];
      if (!got || !Object.keys(got.kpi).length) throw new Error('No data for ' + S.school.name + ' was found in this file. Is it the PIRPA Excel of this school?');
      const fromQ = res.detected.profileId;
      const rec = S.rec;
      const same = fromQ === S.quarter;
      // Numbers: take as-is when same quarter; from an earlier quarter only stable/structural items are kept (people, KRAs) unless the user confirms
      const merge = same || await confirmBox(`This file is the ${P.PROFILES[fromQ].label} template, but you are working on ${P.PROFILES[S.quarter].label}.`, 'Copy its numbers and texts as a starting point (you will update them)', 'Copy only names and signatories');
      if (merge) { Object.assign(rec.kpi, got.kpi); Object.entries(got.notes).forEach(([k, v]) => rec.notes[k] = Object.assign({}, rec.notes[k], v)); Object.entries(got.sections).forEach(([k, v]) => { if (P.PROFILES[S.quarter].sections.some(s => s[0] === k) || !same) rec.sections[k] = v; }); }
      Object.entries(got.people).forEach(([k, v]) => { if (v) rec.people[k] = v; });
      rec.source = 'imported: ' + f.name;
      // keep a copy of the earlier quarter for comparison if we don't have one
      if (!same && P.PROFILES[S.quarter].compareWith === fromQ && !S.prev) { const pr = P.blankRecord(S.school, fromQ); Object.assign(pr, { kpi: got.kpi, notes: got.notes, sections: got.sections, status: 'submitted', source: 'imported: ' + f.name }); pr.people = Object.assign(pr.people, got.people); await Store.saveRecord(pr); S.prev = pr; }
      await Store.saveRecord(rec);
      const kp = Object.keys(got.kpi).map(k => P.KPIS[k].title), sc = Object.entries(got.sections).map(([k, v]) => `${P.SECTIONS[k].title} (${v.length})`);
      $('#imp-log').innerHTML = `<div class="ok-box"><b>Read from ${esc(f.name)}</b> (${esc(P.PROFILES[fromQ].label)} template)<br>Indicators: ${esc(kp.join(', '))}<br>${sc.length ? 'Sections: ' + esc(sc.join(', ')) + '<br>' : ''}${res.log.map(l => '⚠ ' + esc(l)).join('<br>')}</div>`;
      toast('Imported. Your files are ready.'); setTimeout(() => { S.step = 'start'; viewSchool(); window.scrollTo(0, 0); }, 1600);
    });
    inp.onchange = () => inp.files[0] && go(inp.files[0]);
    drop.ondragover = e => { e.preventDefault(); drop.classList.add('over'); }; drop.ondragleave = () => drop.classList.remove('over');
    drop.ondrop = e => { e.preventDefault(); drop.classList.remove('over'); const f = e.dataTransfer.files[0]; if (f) go(f); };
  }
  function confirmBox(msg, yes, no) {
    return new Promise(res => { const d = $('#dlg'); d.querySelector('p').textContent = msg; const [b1, b2] = d.querySelectorAll('button'); b1.textContent = yes; b2.textContent = no; d.hidden = false; b1.onclick = () => { d.hidden = true; res(true); }; b2.onclick = () => { d.hidden = true; res(false); }; });
  }

  /* ----- step 2: KPIs ----- */
  const inpN = (k, f, v, extra) => `<input type="number" min="0" inputmode="numeric" data-k="${k}" data-f="${esc(f)}" value="${v === undefined || v === '' ? '' : esc(v)}" ${extra || ''}>`;
  function kpiTable(id) {
    const def = P.KPIS[id], o = S.rec.kpi[id] || {}, prof = P.PROFILES[S.quarter], grades = P.gradesFor(S.rec.levels);
    const sumRow = (keys) => fmt(keys.reduce((a, k) => a + n(o[k]), 0));
    if (def.form === 'gradesMF') return `<table class="grid"><thead><tr><th>Grade</th><th>Male</th><th>Female</th><th>Total</th></tr></thead><tbody>${grades.map(gr => `<tr><th>${P.GR_NAME[gr]}</th><td>${inpN(id, gr + '.m', o[gr + '.m'])}</td><td>${inpN(id, gr + '.f', o[gr + '.f'])}</td><td class="tot">${sumRow([gr + '.m', gr + '.f'])}</td></tr>`).join('')}</tbody></table>`;
    if (def.form === 'crla') return `<p class="hint">CRLA ${esc(prof.period)} results: number of learners per level.</p><table class="grid"><thead><tr><th></th>${P.CRLA_LV_NAME.map(l => `<th>${l}</th>`).join('')}<th>Total</th></tr></thead><tbody>${P.CRLA_GRP.map(gp => `<tr><th>${P.CRLA_GRP_NAME[gp]}</th>${P.CRLA_LV.map(l => `<td>${inpN(id, gp + '.' + l, o[gp + '.' + l])}</td>`).join('')}<td class="tot">${sumRow(P.CRLA_LV.map(l => gp + '.' + l))}</td></tr>`).join('')}</tbody></table>`;
    if (def.form === 'phil') {
      const gs = P.PHIL_GR.filter(g => grades.includes(g)); const per = prof.philPeriods;
      return `<p class="hint">Group Screening Test. Cut-off: ≤13 for Grades 4–6, ≤18 for Grades 7–11. "Frustration" column = learners at or below the cut-off.</p><table class="grid"><thead><tr><th>Grade</th>${per.map(p => `<th>Enrolment ${p.toUpperCase()}</th><th>Tested ${p.toUpperCase()}</th><th>≤ cut-off ${p.toUpperCase()}</th>`).join('')}</tr></thead><tbody>${gs.map(gr => `<tr><th>${P.GR_NAME[gr]}</th>${per.map(p => ['enrol_', 'tested_', 'gst_'].map(c => `<td>${inpN(id, gr + '.' + c + p, o[gr + '.' + c + p])}</td>`).join('')).join('')}</tr>`).join('')}</tbody></table>`;
    }
    if (def.form === 'rma') {
      const gs = P.RMA_GR.filter(g => grades.includes(g)); const per = prof.rmaPeriods; const lab = { p1: 'BOSY', p2: 'MOSY' };
      return (prof.rmaNotKpi ? '<p class="hint">Per the division template, RMA is not a KPI this quarter. Fill it if you have the data; it appears in the presentation as reference.</p>' : '') + per.map(p => `<h4>${lab[p]}</h4><table class="grid"><thead><tr><th>Grade</th>${P.RMA_LV_NAME.map(l => `<th>${l}</th>`).join('')}<th>Total</th></tr></thead><tbody>${gs.map(gr => `<tr><th>${P.GR_NAME[gr]}</th>${P.RMA_LV.map(l => `<td>${inpN(id, gr + '.' + p + '.' + l, o[gr + '.' + p + '.' + l])}</td>`).join('')}<td class="tot">${sumRow(P.RMA_LV.map(l => gr + '.' + p + '.' + l))}</td></tr>`).join('')}</tbody></table>`).join('');
    }
    if (def.form === 'rowsMF') return `<table class="grid"><thead><tr><th></th><th>Male</th><th>Female</th><th>Total</th></tr></thead><tbody>${def.rows.map(r => `<tr><th>${def.rowNames[r]}</th><td>${inpN(id, r + '.m', o[r + '.m'])}</td><td>${inpN(id, r + '.f', o[r + '.f'])}</td><td class="tot">${sumRow([r + '.m', r + '.f'])}</td></tr>`).join('')}</tbody></table>`;
    if (def.form === 'awards') return `<table class="grid"><thead><tr><th>Awardee</th>${P.AW_LV_NAME.map(l => `<th>${l}</th>`).join('')}<th>Total</th></tr></thead><tbody>${P.AW_ROWS.map(r => `<tr><th>${P.AW_ROW_NAME[r]}</th>${P.AW_LV.map(l => `<td>${inpN(id, r + '.' + l, o[r + '.' + l])}</td>`).join('')}<td class="tot">${sumRow(P.AW_LV.map(l => r + '.' + l))}</td></tr>`).join('')}</tbody></table>`;
    // simple
    return `<div class="grid2">${def.keys.filter(k => k !== '_').map(k => P.TEXT_KEYS[k] ? `<label>${esc(def.labels[k])}<input data-k="${id}" data-f="${k}" value="${esc(o[k] || '')}"></label>` : `<label>${esc(def.labels[k])}${k === 'liquidated' ? `<select data-k="${id}" data-f="${k}"><option value=""></option><option value="1" ${o[k] === 1 || o[k] === '1' ? 'selected' : ''}>1 – Yes, liquidated</option><option value="0" ${o[k] === 0 || o[k] === '0' ? 'selected' : ''}>0 – Not yet</option></select>` : inpN(id, k, o[k])}</label>`).join('')}</div>`;
  }
  function prevLine(id) {
    if (!S.prev) return ''; const t = P.totals(S.prev, S.prev.quarter), q = P.PROFILES[S.prev.quarter].ordinal + ' Qtr';
    const m = { lrdo: () => `${t.lrdo.all.t} learners at risk`, crla: () => `${t.crla.rgl} of ${t.crla.total} reading at grade level`, philEng: () => `${t.philEng.bosy.gst} at/below cut-off (BOSY)`, philFil: () => `${t.philFil.bosy.gst} at/below cut-off (BOSY)`, rma: () => `${t.rma.p1.total} learners assessed`, instSup: () => `${t.instSup.actual}/${t.instSup.target}`, lac: () => `${t.lac.t} teachers`, otherTr: () => `${t.otherTr.t} teachers`, trained: () => `${t.trained.teachers.t} teachers, ${t.trained.sh.t} school head`, awards: () => `${t.awards.total} awards`, stake: () => `${t.stake.count} stakeholders, ₱${fmt(t.stake.amount)}`, mooe: () => t.mooe.liquidated ? 'liquidated' : 'not liquidated', bully: () => `${t.bully.all.t} cases` };
    return m[id] ? `<span class="prev">${q}: ${esc(m[id]())}</span>` : '';
  }
  function stepKpi() {
    const prof = P.PROFILES[S.quarter], rec = S.rec;
    $('#panel').innerHTML = `<h2>Performance indicators · ${esc(prof.label)}</h2>
      <p class="note">Blank means not yet encoded; type 0 when the answer is zero. Totals compute by themselves.</p>
      <div class="assist"><button class="btn small" id="draft-all">Draft characterization &amp; highlights from the numbers</button><span class="note">Fills empty boxes only, with your school's own numbers and last quarter's comparison. Edit freely.</span></div>
      ${prof.kpis.map(id => { const def = P.KPIS[id], nt = rec.notes[id] || {}; const filled = Object.keys(rec.kpi[id] || {}).length > 0; return `
      <details class="kpi" ${filled ? '' : 'open'}>
        <summary><span class="pillar">${esc(def.pillar)}</span><span class="kt">${esc(def.title)}</span>${prevLine(id)}<span class="dot ${filled ? 'ok' : ''}">${filled ? '✓' : ''}</span></summary>
        <div class="kbody">${kpiTable(id)}
          <details class="notes" ${Object.values(nt).some(Boolean) ? 'open' : ''}><summary>Characterization, issues, factors &amp; highlights</summary>
            <button class="btn small ghost" data-draft="${id}">Draft from the numbers</button>
            <div class="grid2">${P.KPI_NOTES.map(([f, l]) => `<label>${l}<textarea rows="2" data-n="${id}" data-f="${f}">${esc(nt[f] || '')}</textarea></label>`).join('')}</div>
          </details>
          <p class="mov">MOV: ${esc(def.mov)}</p>
        </div>
      </details>`; }).join('')}
      <div class="next"><button class="btn ghost" data-go="start">← Back</button><button class="btn primary" data-go="narr">Next: Accomplishments & narrative →</button></div>`;
    wireNext();
    $('#draft-all').onclick = () => { const k = P.NARR.fillEmptyNotes(rec, S.prev); scheduleSave(); toast(k ? k + ' boxes drafted from your numbers' : 'Nothing to draft: boxes are filled or numbers are blank'); viewSchool(); };
    $('#panel').querySelectorAll('[data-draft]').forEach(b => b.onclick = () => { const id = b.dataset.draft; const d = P.NARR.draftKpi(id, rec, S.prev); const o = rec.notes[id] = rec.notes[id] || {}; Object.entries(d).forEach(([f, v]) => { if (v) o[f] = v; }); scheduleSave(); viewSchool(); toast(Object.keys(d).length ? 'Drafted. Edit as needed.' : 'Encode the numbers first.'); });
  }

  /* ----- step 3: narrative sections ----- */
  function stepNarr() {
    const prof = P.PROFILES[S.quarter], rec = S.rec;
    $('#panel').innerHTML = `<h2>Accomplishments &amp; narrative</h2><p class="note">These are the parts the ${esc(prof.label)} template asks for, in its order.</p>
      ${prof.sections.map(([sid]) => { const def = P.SECTIONS[sid]; const list = rec.sections[sid] && rec.sections[sid].length ? rec.sections[sid] : [{}]; const cols = def.cols; return `
      <section class="sec"><h3>${esc(def.title)}${P.OPTIONAL_SECTIONS.includes(sid) ? ' <span class="opt">optional</span>' : ''}</h3>
        ${P.OPTIONAL_SECTIONS.includes(sid) && !(rec.sections[sid] || []).some(r => Object.values(r).some(v => v !== '' && v != null)) ? `<p class="note">Nothing to report? <button class="btn small" data-none="${sid}">None this quarter</button></p>` : ''}
        <div class="scroll"><table class="edit"><thead><tr>${cols.map(c => `<th>${esc(c[1])}</th>`).join('')}<th></th></tr></thead><tbody>
        ${list.map((row, i) => `<tr>${cols.map(([f, , t]) => `<td>${t === 'n' ? `<input type="number" min="0" data-s="${sid}" data-i="${i}" data-f="${f}" value="${esc(row[f] == null ? '' : row[f])}">` : `<textarea rows="2" data-s="${sid}" data-i="${i}" data-f="${f}">${esc(row[f] || '')}</textarea>`}</td>`).join('')}<td><button class="x" data-del="${sid}:${i}" title="Remove row" aria-label="Remove row">×</button></td></tr>`).join('')}
        </tbody></table></div>
        ${def.max && list.length >= def.max ? '' : `<button class="btn small" data-add="${sid}">+ Add row</button>`}
      </section>`; }).join('')}
      <div class="next"><button class="btn ghost" data-go="kpi">← Back</button><button class="btn primary" data-go="photos">Next: Photos →</button></div>`;
    wireNext();
    $('#panel').querySelectorAll('[data-add]').forEach(b => b.onclick = () => { const sid = b.dataset.add; rec.sections[sid] = (rec.sections[sid] && rec.sections[sid].length ? rec.sections[sid] : [{}]); rec.sections[sid].push({}); scheduleSave(); viewSchool(); });
    $('#panel').querySelectorAll('[data-del]').forEach(b => b.onclick = () => { const [sid, i] = b.dataset.del.split(':'); (rec.sections[sid] || []).splice(+i, 1); scheduleSave(); viewSchool(); });
    $('#panel').querySelectorAll('[data-none]').forEach(b => b.onclick = () => { const sid = b.dataset.none; rec.sections[sid] = [{ [P.SECTIONS[sid].cols[0][0]]: P.NONE_TEXT }]; scheduleSave(); viewSchool(); });
  }

  /* ----- step 4: photos & captions ----- */
  function stepPhotos() {
    $('#panel').innerHTML = `<h2>Photos &amp; captions</h2><p class="note">Up to 6 photos. Captions are written for you from the school's details; edit any of them. Photos appear in the presentation ("Quarter in Pictures"), the M&amp;E tool and the Post-PIRPA report.</p>
      <label class="drop"><b>Add photos</b><input type="file" id="pfile" accept="image/*" multiple hidden></label>
      ${S.photos.length ? '<button class="btn small ghost" id="recap">Rewrite all captions from the school details</button>' : ''}
      <div class="photos">${S.photos.map((p, i) => `<figure><img src="${p.data}" alt="PIRPA photo ${i + 1}"><button class="x" data-pdel="${i}" aria-label="Remove photo">×</button><textarea rows="3" data-cap="${i}" aria-label="Caption ${i + 1}">${esc(p.caption)}</textarea></figure>`).join('')}</div>
      <div class="next"><button class="btn ghost" data-go="narr">← Back</button><button class="btn primary" data-go="gen">Next: Check, generate & submit →</button></div>`;
    wireNext();
    $('#pfile').onchange = async e => { const files = Array.from(e.target.files).slice(0, 6 - S.photos.length); for (const f of files) S.photos.push({ data: await shrink(f), caption: '' }); const caps = P.NARR.captions(S.rec, S.profile, S.photos.length); S.photos.forEach((p, i) => { if (!p.caption) p.caption = caps[i]; }); savePhotos(); viewSchool(); };
    if ($('#recap')) $('#recap').onclick = () => { const caps = P.NARR.captions(S.rec, S.profile, S.photos.length); S.photos.forEach((p, i) => p.caption = caps[i]); savePhotos(); viewSchool(); };
    $('#panel').querySelectorAll('[data-pdel]').forEach(b => b.onclick = () => { S.photos.splice(+b.dataset.pdel, 1); savePhotos(); viewSchool(); });
  }
  function shrink(file, max, type) { max = max || 960; return new Promise(res => { const img = new Image(); img.onload = () => { const k = Math.min(1, max / Math.max(img.width, img.height)); const c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k); c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); res(c.toDataURL(type || 'image/jpeg', 0.66)); URL.revokeObjectURL(img.src); }; img.src = URL.createObjectURL(file); }); }

  /* ----- step 5: generate ----- */
  const OUT = [
    ['xlsx', 'Quarterly Accomplishment', 'Official division template, filled', 'xlsx'],
    ['pptx', 'PIRPA/MEA Presentation', 'Division slide design, no animations (save as PDF for upload)', 'pptx'],
    ['me', 'M&E Tool', 'Enclosure No. 2, evident items pre-checked', 'docx'],
    ['val', 'Validation Checklist', 'KRAs and MOVs from your WFP/PPAs', 'docx'],
    ['post', 'Post-PIRPA Report', 'Drafted from your data — edit below', 'docx']
  ];
  const OWN_KINDS = [['pptx', 'Presentation', '.pptx,.ppt,.pdf'], ['post', 'Post-PIRPA Report', '.docx,.doc,.pdf'], ['me', 'M&E Tool', '.docx,.doc,.pdf']];
  const own = k => (S.rec && S.rec.own && S.rec.own[k]) || null;
  async function makeFile(kind, rec, prof, opts) {
    opts = opts || {};
    // the school uploaded its own version of this file: hand that out instead of the generated one
    if (rec.own && rec.own[kind] && rec.own[kind].id && !opts.generated) { const f = await Store.getFile(rec.schoolId, rec.quarter, rec.own[kind].id); if (f) return [`${tag(rec)}_${qtag(rec.quarter)}_OWN_${f.name}`, f.blob]; }
    const base = `${tag(rec)}_${qtag(rec.quarter)}`;
    if (kind === 'xlsx') { await need('exceljs'); const r = await P.buildWorkbook(await getTemplate(rec.quarter), [rec], rec.quarter, 'school'); if (r.log.length) toast(r.log[0], true); return [base + '_PIRPA.xlsx', new Blob([r.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })]; }
    if (kind === 'pptx') { await need('pptx'); const prev = opts.prev !== undefined ? opts.prev : S.prev; const deck = await P.buildDeck([rec], rec.quarter, { assets: await getAssets(), prevRecs: prev ? [prev] : null, photos: opts.photos || [], logo: opts.logo }); return [base + '_PIRPA-MEA_Presentation.pptx', await deck.write({ outputType: 'blob' })]; }
    await need('docx');
    const fn = { me: P.buildMETool, val: P.buildValidation, post: P.buildPost }[kind];
    const d = fn(rec, rec.quarter, opts);
    const nm = { me: '_ME-Tool.docx', val: '_Validation-Checklist.docx', post: '_Post-PIRPA-Report.docx' }[kind];
    return [base + nm, await window.docx.Packer.toBlob(d)];
  }
  function stepGen() {
    const rec = S.rec, prof = P.PROFILES[S.quarter], comp = P.completeness(rec);
    const draft = P.draftPost(rec, S.quarter, null, S.profile);
    const missing = comp.items.filter(i => !i.done && !i.optional);
    const chk = checksFor(rec, S.prev, S.profile), errs = chk.filter(c => c.level === 'error'), warns = chk.filter(c => c.level !== 'error');
    const stepOf = w => w.startsWith('kpi') ? 'kpi' : w.startsWith('sec') ? 'narr' : w === 'photos' ? 'photos' : w === 'post' ? 'gen' : 'start';
    const chkHtml = !chk.length ? '<div class="ok-box"><b>Data checks passed.</b> No inconsistencies found.</div>' : `<div class="checks-box"><h3>Data checks</h3>${[['error', errs, 'To fix before submitting'], ['warn', warns, 'To review']].filter(x => x[1].length).map(([lv, list, t]) => `<p class="ck-h ${lv}">${t} (${list.length})</p><ul class="ck">${list.map((c, i) => `<li class="${lv}">${esc(c.msg)} <span class="ck-act">${c.fix ? `<button class="btn small" data-fix="${chk.indexOf(c)}">${esc(c.fix.label)}</button>` : ''}<button class="btn small ghost" data-goto="${stepOf(c.where)}">Go there</button></span></li>`).join('')}</ul>`).join('')}${chk.filter(c => c.fix).length > 1 ? `<button class="btn small" id="fixall">Apply all ${chk.filter(c => c.fix).length} suggested fixes</button>` : ''}</div>`;
    $('#panel').innerHTML = `<h2>Check, generate &amp; submit</h2>${chkHtml}
      <div class="assist"><button class="btn small" id="fill-narr">Fill all empty narratives from the data</button><span class="note">KPI characterization and highlights, photo captions; the Post-PIRPA report is always drafted.</span></div>
      ${missing.length ? `<div class="warn-box"><b>Required parts still blank (${comp.done}/${comp.total} done).</b> You can still download; blank parts stay blank.<ul>${missing.map(i => `<li>${esc(i.label)}</li>`).join('')}</ul></div>` : '<div class="ok-box"><b>Ready ✓ All required parts are in.</b> Download below.</div>'}
      ${comp.optionalLeft.length ? `<p class="note">Optional, left blank: ${comp.optionalLeft.map(i => esc(i.label)).join(', ')}. Fine to leave blank when there is nothing to report.</p>` : ''}
      <div class="outs">${OUT.map(([k, t, d, ext]) => `<button class="out" data-make="${k}"><span class="ext ${ext}">${ext.toUpperCase()}</span><b>${t}</b><small>${own(k) ? '✓ Your own file: ' + esc(own(k).name) : d}</small></button>`).join('')}
        <button class="out all" data-make="all"><span class="ext zip">ZIP</span><b>Download all five</b><small>For the usual upload link, if needed</small></button></div>
      <div class="own-box"><h3>Using your own files? <span class="opt">optional</span></h3>
        <p class="note">Made your own presentation, Post-PIRPA report or M&amp;E tool? Upload it here. The district gets yours instead of the generated one. Your data still counts in the district report.</p>
        ${OWN_KINDS.map(([k, label, accept]) => `<div class="own-row"><b>${label}</b>${own(k) ? `<span class="own-ok">✓ ${esc(own(k).name)}</span>${readOnly() ? '' : `<button class="btn small ghost" data-own-del="${k}">Use the generated one</button>`}` : (readOnly() ? '<span class="note">Generated by the app</span>' : `<label class="btn small">Upload my own<input type="file" data-own="${k}" accept="${accept}" hidden></label>`)}</div>`).join('')}
      </div>
      <details class="post"><summary>Edit the Post-PIRPA Report text</summary>
        <p class="note">Drafted from your data. Leave a box empty to keep the draft; type to replace it.</p>
        ${[['intro', 'Introduction'], ['scope', 'Scope of the activity'], ['method', 'Methodology'], ['findings', 'Findings'], ['summary', 'Summary'], ['recommendations', 'Recommendations']].map(([f, l]) => `<label>${l}<textarea rows="${f === 'findings' ? 7 : 3}" data-o="post" data-f="${f}" placeholder="${esc(draft[f])}">${esc(rec.post[f] || '')}</textarea></label>`).join('')}
      </details>
      ${Store.session.role === 'school' || S.editingFor ? `<div class="submit-row">
        <button class="btn primary big" id="submit" ${rec.status === 'validated' || errs.length ? 'disabled' : ''}>${rec.status === 'submitted' ? 'Update submission' : rec.status === 'validated' ? 'Validated by district' : 'Submit to district'}</button>
        <p class="note">${errs.length ? `<b>Fix the ${errs.length} data ${errs.length === 1 ? 'error' : 'errors'} above to submit.</b> ` : ''}Submitting tells the district your PIRPA is ready. They see your data live even before you submit; you can still edit after submitting until it is validated.</p></div>` : ''}
      <div class="fallback"><b>System not available on the day?</b> Download all five here (they are saved on this device too), then upload them to the usual link as before. Nothing else changes.</div>`;
    $('#panel').querySelectorAll('[data-fix]').forEach(b => b.onclick = () => { chk[+b.dataset.fix].fix.apply(rec); scheduleSave(); toast('Fixed'); viewSchool(); });
    $('#panel').querySelectorAll('[data-goto]').forEach(b => b.onclick = () => { S.step = b.dataset.goto; viewSchool(); window.scrollTo(0, 0); });
    if ($('#fixall')) $('#fixall').onclick = () => { chk.filter(c => c.fix).forEach(c => { try { c.fix.apply(rec); } catch (e) { } }); scheduleSave(); toast('Suggested fixes applied — review the remaining items'); viewSchool(); };
    $('#fill-narr').onclick = () => { const k = P.NARR.fillEmptyNotes(rec, S.prev); const caps = P.NARR.captions(rec, S.profile, S.photos.length); let c = 0; S.photos.forEach((p, i) => { if (!p.caption) { p.caption = caps[i]; c++; } }); if (c) savePhotos(); scheduleSave(); toast(`${k} narrative boxes and ${c} captions filled`); viewSchool(); };
    $('#panel').querySelectorAll('[data-make]').forEach(b => b.onclick = () => busy('Generating…', async () => {
      if (b.dataset.make === 'all') {
        await need('zip'); const z = new window.JSZip();
        for (const [k] of OUT) { const [nm, blob] = await makeFile(k, rec, prof, outOpts()); z.file(nm, blob); }
        await saveBlob(`${tag(rec)}_${qtag(rec.quarter)}_PIRPA-files.zip`, await z.generateAsync({ type: 'blob' }));
      } else { const [nm, blob] = await makeFile(b.dataset.make, rec, prof, outOpts()); await saveBlob(nm, blob); }
    }));
    $('#panel').querySelectorAll('[data-own]').forEach(inp => inp.onchange = () => { const f = inp.files[0], k = inp.dataset.own; if (!f) return; busy('Uploading ' + f.name + '…', async () => {
      if (f.size > 20 * 1024 * 1024) throw new Error('That file is over 20 MB. Save it smaller (e.g. compress pictures) and try again.');
      const label = OWN_KINDS.find(x => x[0] === k)[1];
      const j = await Store.uploadFile(rec, `OWN ${label} - ${f.name}`, f); if (!j || !j.id) throw new Error('Uploading your own file needs the internet. Try again when online.');
      rec.own = rec.own || {}; rec.own[k] = { id: j.id, name: f.name, mime: f.type, at: new Date().toISOString() };
      await Store.saveRecord(rec); toast('Uploaded. The district will get your own ' + label.toLowerCase() + '.'); viewSchool(); }); });
    $('#panel').querySelectorAll('[data-own-del]').forEach(b => b.onclick = () => busy('Saving…', async () => { delete rec.own[b.dataset.ownDel]; await Store.saveRecord(rec); toast('Back to the generated file.'); viewSchool(); }));
    const sb = $('#submit'); if (sb) sb.onclick = () => busy('Submitting…', async () => {
      if (checksFor(rec, S.prev, S.profile).some(c => c.level === 'error')) throw new Error('Fix the data errors first.');
      rec.status = 'submitted'; rec.submitted = new Date().toISOString(); const r = await Store.saveRecord(rec);
      if (r.where === 'server') { try { await need('exceljs', 'pptx', 'docx'); const [nm, blob] = await makeFile('xlsx', rec, prof, outOpts()); await Store.uploadFile(rec, nm, blob); } catch (e) { console.warn(e); } }
      toast(r.where === 'server' ? 'Submitted. The district can see it now.' : 'Marked as submitted on this device. It will reach the district when you are back online.'); viewSchool();
    });
  }

  /* ================================================================ DISTRICT */
  function stopPoll() { clearInterval(S.poll); S.poll = null; }
  async function loadDistrict(d) {
    S.district = d; const all = await Store.listRecords({ quarter: S.quarter, district: d });
    S.list = all.filter(r => !String(r.schoolId).startsWith('D-'));
    S.drec = all.find(r => r.schoolId === 'D-' + d) || (await Store.getRecord('D-' + d, S.quarter)) || { schoolId: 'D-' + d, district: d, quarter: S.quarter, status: 'draft', picks: {}, conduct: { date: '', venue: '', participants: '', mode: 'Face-to-face' }, people: { head: '', headPos: 'Public Schools District Supervisor', preparer: '', preparerPos: '' }, monitor: {}, post: {} };
  }
  /* ---------- what goes into the district report ----------
     Numbers: always every school, summed by the system.
     Texts (highlights, good practices, issues, insights): the district picks. Until it picks, sensible defaults apply. */
  const PICK_SECS = [['top3', r => r.actual || r.target], ['good', r => r.practice], ['issues', r => [r.output, r.operational, r.policy, r.mgmt].filter(Boolean).join(' – ')], ['gaps', r => r.gap], ['underOver', r => r.physical || r.reason], ['insights', r => r.text]];
  function defaultPick(sid, i, row) { if (sid === 'top3' || sid === 'insights') return i === 0; return true; }
  function isPicked(drec, rec, sid, i, row) { const k = `${rec.schoolId}|${sid}|${i}`; const pk = (drec && drec.picks) || {}; return k in pk ? !!pk[k] : defaultPick(sid, i, row); }
  function applyPicks(recs, drec) { return recs.map(r => { const c = JSON.parse(JSON.stringify(r)); PICK_SECS.forEach(([sid]) => { c.sections[sid] = (r.sections[sid] || []).filter((row, i) => isPicked(drec, r, sid, i, row)); }); return c; }); }
  function saveDrec() { clearTimeout(S.dtimer); S.dtimer = setTimeout(() => Store.saveRecord(S.drec).then(() => toast('District details saved')).catch(e => toast(e.message, true)), 900); }
  function districtRows(d) {
    const schools = Store.roster().filter(s => s.district === d);
    return schools.map(s => { const rec = S.list.find(r => r.schoolId === s.id) || null; const ck = rec ? P.runChecks(rec, { roster: Store.roster() }) : []; return { s, rec, comp: rec ? P.completeness(rec) : null, t: rec ? P.totals(rec) : null, err: ck.filter(c => c.level === 'error').length, warn: ck.filter(c => c.level !== 'error').length }; });
  }
  function viewDistrict(d, fromDivision) {
    const prof = P.PROFILES[S.quarter]; const rows = districtRows(d);
    const sub = rows.filter(r => r.rec && r.rec.status !== 'draft').length, val = rows.filter(r => r.rec && r.rec.status === 'validated').length, started = rows.filter(r => r.rec).length;
    const recs = rows.filter(r => r.rec).map(r => r.rec);
    const T = recs.length ? P.totals(P.rollup(recs.length === 1 ? recs : recs)) : null;
    const lrdo = T ? T.lrdo.all.t : 0, liq = recs.filter(r => n((r.kpi.mooe || {}).liquidated)).length;
    $('#main').innerHTML = `
      <div class="school-top"><div>${fromDivision ? '<button class="btn ghost" id="back">← All districts</button>' : ''}<h1>District of ${esc(d)}</h1><p class="sub">${esc(prof.label)} · school deadline ${esc(prof.deadline || '—')} · district submission ${esc(prof.districtDeadline || '—')} · <span id="live">updated ${new Date().toLocaleTimeString('en-PH')}</span></p></div></div>
      <div class="stats">
        <div><b>${sub}/${rows.length}</b><span>schools submitted</span></div>
        <div><b>${val}</b><span>validated</span></div>
        <div><b>${started - sub}</b><span>still encoding</span></div>
        <div><b>${fmt(lrdo)}</b><span>learners at risk of dropping out</span></div>
        <div><b>${liq}/${rows.length}</b><span>MOOE liquidated</span></div>
      </div>
      <div class="scroll"><table class="board stack"><thead><tr><th>School</th><th>Status</th><th>Complete</th><th>Updated</th><th>LRDO</th><th>Supervision</th><th>MOOE</th><th>Checks</th><th></th></tr></thead><tbody>
      ${rows.map(({ s, rec, comp, t, err, warn }) => `<tr><td><b>${esc(s.name)}</b>${rec && rec.source === 'sample' ? '<span class="tag-sample">sample</span>' : ''}<br><small>${esc(s.id)}</small></td>
        <td>${rec ? `<span class="st st-${rec.status}">${statusLabel(rec.status)}</span>` : '<span class="st st-none">Not started</span>'}</td>
        <td>${comp ? `<div class="bar sm"><i style="width:${comp.pct}%"></i></div>${comp.pct}%` : '—'}</td>
        <td>${rec && rec.updated ? new Date(rec.updated).toLocaleString('en-PH', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }) : '—'}</td>
        <td class="num">${t ? fmt(t.lrdo.all.t) : '—'}</td><td class="num">${t && t.instSup.target ? t.instSup.actual + '/' + t.instSup.target : '—'}</td><td>${t ? (t.mooe.liquidated ? 'Liquidated' : '—') : '—'}</td><td>${rec ? (err ? `<span class="badge err">${err} to fix</span> ` : '') + (warn ? `<span class="badge">${warn} to review</span>` : '') + (!err && !warn ? '✓' : '') : '—'}</td>
        <td><button class="btn small" data-open="${esc(s.id)}">${rec ? 'Open' : 'Encode'}</button></td></tr>`).join('')}
      </tbody></table></div>
      <h2>District outputs</h2>
      <div class="outs">
        <button class="out" data-d="xlsx"><span class="ext xlsx">XLSX</span><b>District Consolidated Performance Indicators</b><small>Official template, one row per school</small></button>
        <button class="out" data-d="pptx"><span class="ext pptx">PPTX</span><b>District PIRPA/MEA Presentation</b><small>All schools rolled up, with graphs, photos and highlights picked by importance</small></button>
        <button class="out" data-d="acc"><span class="ext xlsx">XLSX</span><b>District Accomplishment Report</b><small>Sections A–J, one row per school under each KRA, totals computed</small></button>
        <button class="out" data-d="zip"><span class="ext zip">ZIP</span><b>All school files</b><small>Every school's five files, in folders</small></button>
      </div>
      <div class="grid2 sign4">
        <label>Accomplishment report: prepared by<input data-dp="accPrep" value="${esc(S.drec.people.accPrep || '')}" placeholder="e.g. District M&amp;E Coordinator's name" data-ok="1"></label>
        <label>Position<input data-dp="accPrepPos" value="${esc(S.drec.people.accPrepPos || '')}" placeholder="District M&amp;E Coordinator" data-ok="1"></label>
        <label>Noted by<input data-dp="accNoted" value="${esc(S.drec.people.accNoted || '')}" placeholder="PSDS name" data-ok="1"></label>
        <label>Position<input data-dp="accNotedPos" value="${esc(S.drec.people.accNotedPos || '')}" placeholder="Public Schools District Supervisor" data-ok="1"></label>
      </div>
      <div class="grid2">
        <label>Prepared by (district)<input id="d-prep" value="${esc(localStorage.getItem('pirpa:dprep:' + d) || '')}" placeholder="PSDS name" data-ok="1"></label>
        <label>Presenter shown on the title slide<input id="d-pres" value="${esc(localStorage.getItem('pirpa:dpres:' + d) || '')}" placeholder="e.g. DR. JOYCE M. TORIAGA, PSDS" data-ok="1"></label>
      </div>
      <details class="picks"><summary><b>What goes into the district report</b> — numbers from all schools are summed automatically; choose the texts</summary>
        <p class="note">Default until you choose: each school's first highlight and first insight, and all good practices and issues. Ticks are saved for the district.</p>
        ${PICK_SECS.map(([sid, txt]) => { const items = rows.filter(r => r.rec).flatMap(r => (r.rec.sections[sid] || []).map((row, i) => ({ r: r.rec, row, i }))).filter(x => String(txt(x.row) || '').trim()); if (!items.length) return ''; return `<h4>${esc(P.SECTIONS[sid].title)} <small class="note">(${items.filter(x => isPicked(S.drec, x.r, sid, x.i, x.row)).length} of ${items.length})</small></h4><ul class="pick">${items.map(x => `<li><label class="chk"><input type="checkbox" data-pick="${esc(x.r.schoolId + '|' + sid + '|' + x.i)}" ${isPicked(S.drec, x.r, sid, x.i, x.row) ? 'checked' : ''} data-ok="1"> <b>${esc(x.r.school)}</b> ${esc(txt(x.row))}</label></li>`).join('')}</ul>`; }).join('') || '<p class="note">No texts encoded yet.</p>'}
      </details>
      <details class="picks"><summary><b>District PIRPA/MEA documents</b> (optional) — district M&amp;E tool and Post-PIRPA report</summary>
        <div class="grid3">
          <label>Date of District PIRPA<input type="date" data-dc="date" value="${esc(S.drec.conduct.date)}" data-ok="1"></label>
          <label>Venue<input data-dc="venue" value="${esc(S.drec.conduct.venue)}" data-ok="1"></label>
          <label>No. of participants<input type="number" min="0" data-dc="participants" value="${esc(S.drec.conduct.participants)}" data-ok="1"></label>
          <label>Mode<select data-dc="mode" data-ok="1">${['Face-to-face', 'Online', 'Blended'].map(m => `<option ${S.drec.conduct.mode === m ? 'selected' : ''}>${m}</option>`).join('')}</select></label>
        </div>
        <div class="grid2"><label>General observations (M&amp;E tool)<textarea rows="2" data-dm="observations" data-ok="1">${esc((S.drec.monitor || {}).observations || '')}</textarea></label><label>Recommendations<textarea rows="2" data-dm="recommendations" data-ok="1">${esc((S.drec.monitor || {}).recommendations || '')}</textarea></label><label>Monitored by (division personnel in charge)<input data-dm="by" value="${esc((S.drec.monitor || {}).by || '')}" data-ok="1"></label><label>Post-PIRPA prepared by<input data-dp="head" value="${esc(S.drec.people.head || '')}" data-ok="1" placeholder="e.g. District PIRPA Coordinator"></label></div>
        <div class="outs"><button class="out" data-dd="me"><span class="ext docx">DOCX</span><b>District M&amp;E Tool</b><small>Pre-checked from the schools' data</small></button><button class="out" data-dd="post"><span class="ext docx">DOCX</span><b>District Post-PIRPA Report</b><small>Drafted from the consolidated data</small></button></div>
      </details>
      <details class="fallback-tool"><summary><b>Schools submitted Excel files the usual way?</b> Drop them here to consolidate</summary>
        <p class="note">Use this when the system was down or a school did not encode online. Each file is read and shown on the board above; nothing is lost.</p>
        <label class="drop"><b>Drop or choose school PIRPA Excel files</b><input type="file" id="dfiles" accept=".xlsx,.xls,.xlsm" multiple hidden data-ok="1"></label><div id="dlog"></div>
      </details>
      ${Store.mode === 'demo' ? `<p class="note">Demo: <button class="btn small" id="sample">Fill other schools with sample numbers</button> <button class="btn small ghost" id="clear">Remove sample data</button> (sample rows are marked "sample" and are for trying the district outputs only).</p>` : ''}`;
    if ($('#back')) $('#back').onclick = () => { S.district = null; route(); };
    ['d-prep', 'd-pres'].forEach(id => $('#' + id).oninput = e => localStorage.setItem('pirpa:' + id.replace('-', '') + ':' + d, e.target.value));
    $('#main').querySelectorAll('[data-open]').forEach(b => b.onclick = () => busy('Opening…', async () => { await loadSchool(b.dataset.open); S.step = 'kpi'; S.editingFor = S.rec.updated ? null : b.dataset.open; viewSchoolForDistrict(); }));
    $('#main').querySelectorAll('[data-d]').forEach(b => b.onclick = () => busy('Generating district file…', async () => {
      const all = applyPicks(rows.map(r => r.rec || P.blankRecord(r.s, S.quarter)), S.drec);
      const meta = { district: d, preparer: $('#d-prep').value, presenter: $('#d-pres').value };
      if (b.dataset.d === 'acc') { await need('exceljs'); const r = await P.buildAccomplishment([{ district: d, schools: rows.map(x => x.s), recs: rows.filter(x => x.rec).map(x => x.rec), people: S.drec.people }], S.quarter); await saveBlob(`${d}_${qtag(S.quarter)}_District-PIRPA-Accomplishment-Report.xlsx`, r.blob); if (r.log.length) toast(r.log.join(' '), true); return; }
      if (b.dataset.d === 'xlsx') { await need('exceljs'); const r = await P.buildWorkbook(await getTemplate(S.quarter), all, S.quarter, 'district', meta); if (r.log.length) toast(r.log.join(' '), true); await saveBlob(`${d}_${qtag(S.quarter)}_District-PIRPA-Consolidated.xlsx`, new Blob([r.buffer])); }
      if (b.dataset.d === 'pptx') { await need('pptx'); const prev = P.PROFILES[S.quarter].compareWith ? await Store.listRecords({ quarter: P.PROFILES[S.quarter].compareWith, district: d }) : []; const photos = await districtPhotos(rows, S.quarter); const deck = await P.buildDeck(all, S.quarter, { mode: 'district', district: d, presenter: meta.presenter, assets: await getAssets(), prevRecs: prev.length ? prev : null, photos }); await saveBlob(`${d}_${qtag(S.quarter)}_District-PIRPA-MEA_Presentation.pptx`, await deck.write({ outputType: 'blob' })); }
      if (b.dataset.d === 'zip') { await need('zip', 'exceljs', 'pptx', 'docx'); const z = new window.JSZip(); for (const r of rows.filter(x => x.rec)) { const f = z.folder(r.s.name); const pf = await Store.getProfile(r.s.id), ph = await Store.getPhotos(r.s.id, S.quarter); for (const [k] of OUT) { const [nm, blob] = await makeFile(k, r.rec, P.PROFILES[S.quarter], { prev: null, photos: ph, logo: pf.logo || null, profile: pf }); f.file(nm, blob); } } await saveBlob(`${d}_${qtag(S.quarter)}_All-School-PIRPA-files.zip`, await z.generateAsync({ type: 'blob' })); }
    }));
    $('#main').querySelectorAll('[data-pick]').forEach(cb => cb.onchange = () => { S.drec.picks = S.drec.picks || {}; S.drec.picks[cb.dataset.pick] = cb.checked; saveDrec(); });
    $('#main').querySelectorAll('[data-dc]').forEach(el => el.oninput = el.onchange = () => { S.drec.conduct[el.dataset.dc] = el.value; saveDrec(); });
    $('#main').querySelectorAll('[data-dm]').forEach(el => el.oninput = () => { S.drec.monitor = S.drec.monitor || {}; S.drec.monitor[el.dataset.dm] = el.value; saveDrec(); });
    $('#main').querySelectorAll('[data-dp]').forEach(el => el.oninput = () => { S.drec.people[el.dataset.dp] = el.value; saveDrec(); });
    $('#main').querySelectorAll('[data-dd]').forEach(b => b.onclick = () => busy('Generating…', async () => {
      await need('docx'); const recs = applyPicks(rows.filter(r => r.rec).map(r => r.rec), S.drec); if (!recs.length) throw new Error('No school data yet.');
      const dr = P.districtRecord(recs, S.drec, S.quarter); dr.people.preparerPos = 'District PIRPA Coordinator';
      const doc = b.dataset.dd === 'me' ? P.buildMETool(dr, S.quarter, { schools: recs.length }) : P.buildPost(dr, S.quarter, { extra: { schools: recs.length } });
      await saveBlob(`${d}_${qtag(S.quarter)}_District-${b.dataset.dd === 'me' ? 'ME-Tool' : 'Post-PIRPA-Report'}.docx`, await window.docx.Packer.toBlob(doc));
    }));
    $('#dfiles').onchange = e => busy('Reading files…', async () => {
      await need('xlsx'); const log = [];
      for (const f of Array.from(e.target.files)) {
        try {
          const res = P.importWorkbook(new Uint8Array(await f.arrayBuffer()), { profileId: S.quarter, roster: Store.roster().filter(x => x.district === d) });
          let names = Object.keys(res.schools);
          if (res.detected.schoolName) { const s = Store.roster().find(x => P.sameSchool(x.name, res.detected.schoolName) || P.sameSchool(x.full, res.detected.schoolName)); if (s) { const one = P.importWorkbook(new Uint8Array(await f.arrayBuffer()), { profileId: S.quarter, school: s }); res.schools = { [s.name]: one.schools[s.name] }; names = [s.name]; } }
          for (const nm of names) { const s = Store.roster().find(x => x.name === nm && x.district === d); if (!s) continue; const got = res.schools[nm]; const rec = (S.list.find(r => r.schoolId === s.id)) || P.blankRecord(s, S.quarter); Object.assign(rec.kpi, got.kpi); Object.assign(rec.notes, got.notes); Object.entries(got.sections || {}).forEach(([k, v]) => rec.sections[k] = v); Object.entries(got.people || {}).forEach(([k, v]) => { if (v) rec.people[k] = v; }); rec.source = 'imported by district: ' + f.name; if (rec.status === 'draft') rec.status = 'submitted'; await Store.saveRecord(rec); log.push(`✓ ${f.name} → ${s.name}`); }
          if (!names.length) log.push(`⚠ ${f.name}: no school of ${d} found`);
        } catch (err) { log.push(`⚠ ${f.name}: ${err.message}`); }
      }
      await loadDistrict(d); viewDistrict(d, fromDivision); $('#main').querySelector('.fallback-tool').open = true; $('#dlog').innerHTML = '<div class="ok-box">' + log.map(esc).join('<br>') + '</div>';
    });
    if ($('#sample')) $('#sample').onclick = () => busy('Adding sample data…', async () => { await addSamples(d); await loadDistrict(d); viewDistrict(d, fromDivision); });
    if ($('#clear')) $('#clear').onclick = () => busy('Removing…', async () => { for (const r of S.list.filter(x => x.source === 'sample')) await Store.deleteRecord(r.schoolId, r.quarter); await loadDistrict(d); viewDistrict(d, fromDivision); });
    stopPoll(); S.poll = setInterval(async () => { if (document.hidden || !$('#live') || document.activeElement && /INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName)) return; const open = Array.from($('#main').querySelectorAll('details')).map(x => x.open); try { await loadDistrict(d); viewDistrict(d, fromDivision); $('#main').querySelectorAll('details').forEach((x, i) => { if (open[i]) x.open = true; }); } catch (e) { } }, 30000);
  }
  async function addSamples(d) {
    const rnd = (a, b) => a + Math.floor(Math.random() * (b - a + 1));
    for (const s of Store.roster().filter(x => x.district === d)) {
      if (S.list.find(r => r.schoolId === s.id)) continue;
      const r = P.blankRecord(s, S.quarter); r.source = 'sample'; r.status = ['draft', 'submitted', 'submitted', 'validated'][rnd(0, 3)];
      P.gradesFor(s.levels).forEach(gr => { r.kpi.lrdo = r.kpi.lrdo || {}; r.kpi.lrdo[gr + '.m'] = rnd(0, 10) > 8 ? rnd(1, 3) : 0; r.kpi.lrdo[gr + '.f'] = rnd(0, 10) > 9 ? 1 : 0; });
      r.kpi.crla = {}; P.CRLA_GRP.forEach(gp => P.CRLA_LV.forEach(l => r.kpi.crla[gp + '.' + l] = rnd(0, 8)));
      r.kpi.instSup = { target: 6, actual: rnd(4, 6) }; r.kpi.lac = { m: rnd(0, 3), f: rnd(4, 12) }; r.kpi.otherTr = { m: rnd(0, 2), f: rnd(2, 8) };
      r.kpi.mooe = { liquidated: rnd(0, 6) > 0 ? 1 : 0 }; r.kpi.stake = { count: rnd(2, 12), amount: rnd(2, 30) * 1000 }; r.kpi.bully = {};
      r.sections.summary = [{ kra: 'Curriculum Implementation', outTarget: 6, outAcc: rnd(4, 6), actTarget: 8, actAcc: rnd(5, 8), finTarget: 60000, finAcc: rnd(40, 60) * 1000 }];
      r.sections.top3 = [{ target: 'Reading program sustained', actual: 'Sample highlight' }]; r.people.head = 'SAMPLE SCHOOL HEAD';
      await Store.saveRecord(r);
    }
  }
  function viewSchoolForDistrict() {
    viewSchool();
    // monitor panel for the PSDS
    if (Store.session.role !== 'district' && Store.session.role !== 'division' && Store.session.role !== 'super') return;
    const rec = S.rec, m = rec.monitor;
    const box = document.createElement('section'); box.className = 'monitor';
    box.innerHTML = `<h2>District monitoring &amp; validation</h2>
      <div class="grid2">
        <label>General observations<textarea rows="3" data-m="observations" data-ok="1">${esc(m.observations)}</textarea></label>
        <label>Recommendations<textarea rows="3" data-m="recommendations" data-ok="1">${esc(m.recommendations)}</textarea></label>
        <label>Monitored / validated by<input data-m="by" value="${esc(m.by || rec.people.psds)}" data-ok="1"></label>
        <label>Date of validation<input type="date" data-m="date" value="${esc(m.date)}" data-ok="1"></label>
      </div>
      <div class="outs">${OUT.map(([k, t, , ext]) => `<button class="out" data-make2="${k}"><span class="ext ${ext}">${ext.toUpperCase()}</span><b>${t}</b></button>`).join('')}</div>
      <div class="submit-row"><button class="btn primary" id="validate">${rec.status === 'validated' ? 'Validated ✓ (undo)' : 'Mark as validated'}</button><button class="btn ghost" id="return">Return for revision</button></div>`;
    if (Store.session.role === 'division') box.querySelectorAll('textarea,input').forEach(x => x.disabled = true);
    $('#main').appendChild(box);
    box.addEventListener('input', e => { const f = e.target.dataset.m; if (!f) return; rec.monitor[f] = e.target.value; clearTimeout(S.timer); S.timer = setTimeout(() => Store.saveRecord(rec).then(() => toast('Monitoring notes saved')), 900); });
    box.querySelectorAll('[data-make2]').forEach(b => b.onclick = () => busy('Generating…', async () => { const [nm, blob] = await makeFile(b.dataset.make2, rec, P.PROFILES[S.quarter], outOpts()); await saveBlob(nm, blob); }));
    box.querySelector('#validate').onclick = () => busy('Saving…', async () => { rec.status = rec.status === 'validated' ? 'submitted' : 'validated'; if (rec.status === 'validated' && !rec.monitor.date) rec.monitor.date = new Date().toISOString().slice(0, 10); await Store.saveRecord(rec); viewSchoolForDistrict(); });
    box.querySelector('#return').onclick = () => busy('Saving…', async () => { rec.status = 'returned'; await Store.saveRecord(rec); toast('Returned to the school for revision'); viewSchoolForDistrict(); });
    if (Store.session.role === 'division') box.querySelector('.submit-row').hidden = true;
  }

  /* ================================================================ DIVISION */
  async function viewDivision() {
    const prof = P.PROFILES[S.quarter]; const all = (await Store.listRecords({ quarter: S.quarter })).filter(r => !String(r.schoolId).startsWith('D-')); S.list = all;
    const r = Store.roster(); const districts = Array.from(new Set(r.map(x => x.district)));
    const rows = districts.map(d => { const sch = r.filter(x => x.district === d); const recs = all.filter(x => x.district === d); const T = recs.length ? P.totals(P.rollup(recs)) : null; return { d, n: sch.length, sub: recs.filter(x => x.status !== 'draft').length, val: recs.filter(x => x.status === 'validated').length, T, recs }; });
    const tot = rows.reduce((a, x) => ({ n: a.n + x.n, sub: a.sub + x.sub, val: a.val + x.val }), { n: 0, sub: 0, val: 0 });
    $('#main').innerHTML = `<div class="school-top"><div><h1>Schools Division of Aklan</h1><p class="sub">${esc(prof.label)} · <span id="live">updated ${new Date().toLocaleTimeString('en-PH')}</span></p></div></div>
      <div class="stats"><div><b>${tot.sub}/${tot.n}</b><span>schools submitted</span></div><div><b>${tot.val}</b><span>validated by districts</span></div><div><b>${districts.length}</b><span>districts</span></div></div>
      <div class="scroll"><table class="board stack"><thead><tr><th>District</th><th>Submitted</th><th>Validated</th><th>LRDO</th><th>Reading at grade level</th><th>Supervision</th><th>MOOE liquidated</th><th></th></tr></thead><tbody>
      ${rows.map(x => `<tr><td><b>${esc(x.d)}</b></td><td><div class="bar sm"><i style="width:${Math.round(100 * x.sub / x.n)}%"></i></div>${x.sub}/${x.n}</td><td class="num">${x.val}</td><td class="num">${x.T ? fmt(x.T.lrdo.all.t) : '—'}</td><td class="num">${x.T && x.T.crla.total ? Math.round(100 * x.T.crla.rgl / x.T.crla.total) + '%' : '—'}</td><td class="num">${x.T && x.T.instSup.target ? Math.round(100 * x.T.instSup.actual / x.T.instSup.target) + '%' : '—'}</td><td class="num">${x.recs.filter(r => n((r.kpi.mooe || {}).liquidated)).length}/${x.n}</td><td><button class="btn small" data-dist="${esc(x.d)}">Open</button></td></tr>`).join('')}
      </tbody></table></div>
      <h2>Division outputs</h2>
      <div class="outs"><button class="out" id="alldata"><span class="ext xlsx">XLSX</span><b>All schools' indicators</b><small>One row per school, every KPI, for analysis</small></button>
        <button class="out" id="accdiv"><span class="ext xlsx">XLSX</span><b>Division Accomplishment Report</b><small>Summary by district + each district's sections A–J, one row per school</small></button>
        <button class="out" id="backup"><span class="ext json">JSON</span><b>Backup of all records</b><small>Restore anywhere; protects against data loss</small></button></div>
      <h2>Quarter setup</h2>
      <p class="note">When the division releases a new quarter's template, test it here first. The system reads it by labels, so most changes (moved rows, renamed or reordered sheets, a new KPI sheet) work without code changes.</p>
      <label class="drop"><b>Test a new template</b> — drop the division's Excel template<input type="file" id="tfile" accept=".xlsx" hidden></label><div id="tlog"></div>
      <details><summary>Quarter profiles in use</summary><div class="scroll"><table class="board"><thead><tr><th>Quarter</th><th>Assessment period</th><th>KPIs</th><th>Sections</th><th>Compares with</th></tr></thead><tbody>${Object.entries(P.PROFILES).map(([k, p]) => `<tr><td>${esc(p.label)}</td><td>${esc(p.period)}</td><td>${p.kpis.map(id => esc(P.KPIS[id].title)).join(', ')}</td><td>${p.sections.map(s => esc(P.SECTIONS[s[0]].title)).join(', ')}</td><td>${p.compareWith ? esc(P.PROFILES[p.compareWith].label) : '—'}</td></tr>`).join('')}</tbody></table></div></details>`;
    $('#main').querySelectorAll('[data-dist]').forEach(b => b.onclick = () => busy('Opening…', async () => { await loadDistrict(b.dataset.dist); viewDistrict(b.dataset.dist, true); }));
    $('#alldata').onclick = () => busy('Building…', async () => { await need('exceljs'); await saveBlob(`Aklan_${qtag(S.quarter)}_All-Schools-PIRPA-Indicators.xlsx`, await allDataXlsx(all)); });
    $('#accdiv').onclick = () => busy('Building the division report…', async () => {
      await need('exceljs'); const recs = await Store.listRecords({ quarter: S.quarter }); const ro = Store.roster();
      const list = Array.from(new Set(ro.map(x => x.district))).sort().map(d => { const drec = recs.find(x => x.schoolId === 'D-' + d); return { district: d, schools: ro.filter(x => x.district === d), recs: recs.filter(x => x.district === d && !String(x.schoolId).startsWith('D-')), people: (drec && drec.people) || {} }; });
      const r = await P.buildAccomplishment(list, S.quarter); await saveBlob(`Aklan_${qtag(S.quarter)}_Division-PIRPA-Accomplishment-Report.xlsx`, r.blob); if (r.log.length) toast(r.log.length + ' note(s): ' + r.log.slice(0, 4).join(' ') + (r.log.length > 4 ? ' …' : ''), true);
    });
    $('#backup').onclick = () => saveBlob(`PIRPA_backup_${new Date().toISOString().slice(0, 10)}.json`, new Blob([JSON.stringify(Store.exportAll())], { type: 'application/json' }));
    $('#tfile').onchange = e => busy('Testing template…', async () => { await need('xlsx'); $('#tlog').innerHTML = testTemplate(new Uint8Array(await e.target.files[0].arrayBuffer()), e.target.files[0].name); });
    stopPoll(); S.poll = setInterval(async () => { if (document.hidden || !$('#live') || S.district) return; try { await viewDivision(); } catch (e) { } }, 45000);
  }
  async function allDataXlsx(all) {
    const wb = new window.ExcelJS.Workbook(); const ws = wb.addWorksheet('All schools');
    const cols = [['District', r => r.district], ['School ID', r => r.schoolId], ['School', r => r.schoolFull], ['Status', r => r.status], ['% complete', r => P.completeness(r).pct], ['LRDO total', r => P.totals(r).lrdo.all.t], ['LRDO Elem', r => P.totals(r).lrdo.es.t], ['LRDO JHS', r => P.totals(r).lrdo.jhs.t], ['LRDO SHS', r => P.totals(r).lrdo.shs.t]]
      .concat(P.CRLA_LV.map((l, i) => ['CRLA ' + P.CRLA_LV_NAME[i], r => P.totals(r).crla[l]]))
      .concat([['Supervision target', r => P.totals(r).instSup.target], ['Supervision actual', r => P.totals(r).instSup.actual], ['LAC attendees', r => P.totals(r).lac.t], ['Other training', r => P.totals(r).otherTr.t], ['Awards', r => P.totals(r).awards.total], ['Stakeholders', r => P.totals(r).stake.count], ['Donations (₱)', r => P.totals(r).stake.amount], ['MOOE liquidated', r => P.totals(r).mooe.liquidated], ['Bullying/abuse cases acted upon', r => P.totals(r).bully.all.t], ['Last updated', r => r.updated || '']]);
    ws.addRow(cols.map(c => c[0])).font = { bold: true }; all.sort((a, b) => (a.district + a.school).localeCompare(b.district + b.school)).forEach(r => ws.addRow(cols.map(c => c[1](r))));
    ws.columns.forEach((c, i) => c.width = i < 3 ? 26 : 14); ws.views = [{ state: 'frozen', ySplit: 1, xSplit: 3 }];
    return new Blob([await wb.xlsx.writeBuffer()]);
  }
  function testTemplate(buf, name) {
    const wb = window.XLSX.read(buf, { type: 'array' }); const names = wb.SheetNames; const out = [];
    Object.entries(P.KPIS).forEach(([id, def]) => { const sn = def.sheet.map(re => names.find(x => re.test(x))).find(Boolean); out.push([def.title, sn ? '✓ sheet "' + sn + '"' : '— not in this template']); });
    const known = new Set(Object.values(P.KPIS).flatMap(def => names.filter(x => def.sheet.some(re => re.test(x)))));
    const extra = names.filter(x => !known.has(x));
    const nsn = names.find(x => Object.values(P.PROFILES).some(p => p.narrativeSheet.some(re => re.test(x))));
    let secs = []; if (nsn) { const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[nsn], { header: 1, defval: null }); secs = rows.map(r => r && r[0]).filter(v => typeof v === 'string' && /^[A-K]\.\s*\S/.test(v.trim())).map(v => v.trim()); }
    const knownSec = Object.values(P.SECTIONS).map(s => s.title.toLowerCase());
    return `<div class="ok-box"><b>${esc(name)}</b><table class="board">${out.map(([a, b]) => `<tr><td>${esc(a)}</td><td>${esc(b)}</td></tr>`).join('')}</table>
      ${extra.length ? `<p><b>Sheets the system does not know yet:</b> ${extra.map(esc).join(', ')} — if one is a new KPI, it needs one new entry in the KPI list (js/schema.js).</p>` : ''}
      ${nsn ? `<p><b>Narrative sheet:</b> "${esc(nsn)}" with sections: ${secs.map(esc).join(' · ') || '(none found)'}</p>` : '<p>⚠ No narrative/accomplishment sheet found.</p>'}
      <p class="note">To activate a new quarter: copy the last quarter profile in js/schema.js, set its label, period, KPI list and section titles shown above, and put this template in /templates. Until then, schools can keep using the usual Excel process; their files import later.</p></div>`;
  }

  /* ================================================================ ACCOUNTS */
  async function viewAccounts() {
    const ses = Store.session; const r = Store.roster();
    const users = await Store.listUsers();
    const scopeName = u => u.role === 'school' ? ((r.find(x => x.id === u.scope) || {}).full || u.scope) : u.role === 'district' ? 'District of ' + u.scope : u.role === 'super' ? 'Super Admin' : 'Division';
    const groups = {}; users.forEach(u => { const k = u.role === 'school' ? ((r.find(x => x.id === u.scope) || {}).district || '?') + ' · ' + scopeName(u) : scopeName(u); (groups[k] = groups[k] || []).push(u); });
    const canAddFor = ses.role === 'school' ? r.filter(x => x.id === ses.schoolId) : ses.role === 'district' ? r.filter(x => x.district === ses.district) : r;
    $('#main').innerHTML = `<section class="accounts"><h1>Accounts</h1>
      <p class="lead">${ses.role === 'super' ? 'Full access: every account, every school, every district — including the division account itself.' : ses.role === 'division' ? 'The division keeps the school roster and the district accounts. Districts manage their schools.' : ses.role === 'district' ? 'You manage the accounts of your schools: add an encoder, reset a forgotten PIN, or turn an account off.' : 'Add a PIRPA encoder for your school or reset a PIN. Each person has their own PIN, so the log shows who changed what.'}</p>
      ${Store.mode === 'demo' ? '<p class="note">Demo mode: PINs are shown but not required to sign in.</p>' : ''}
      <div id="pinbox"></div>
      <h2>Add an account</h2>
      <form id="adduser" class="grid3">
        <label>For<select id="u-scope">${ses.role !== 'school' ? `<optgroup label="Schools">${canAddFor.map(x => `<option value="school|${esc(x.id)}">${esc(x.full)}</option>`).join('')}</optgroup>` : canAddFor.map(x => `<option value="school|${esc(x.id)}">${esc(x.full)}</option>`).join('')}
          ${ses.role === 'district' ? `<option value="district|${esc(ses.district)}">District of ${esc(ses.district)}</option>` : ''}
          ${ses.role === 'division' || ses.role === 'super' ? Array.from(new Set(r.map(x => x.district))).map(d => `<option value="district|${esc(d)}">District of ${esc(d)}</option>`).join('') + '<option value="newdistrict|">+ Add a new district…</option><option value="division|AKLAN">Division (admin)</option><option value="viewer|AKLAN">Division (view only: SDS, ASDS, chiefs)</option>' + (ses.role === 'super' ? '<option value="super|">Super Admin (full control — type the sign-in ID below)</option>' : '') : ''}</select></label>
        <label id="u-newdistrict-wrap" hidden>New district name<input id="u-newdistrict" autocomplete="off" placeholder="e.g. ALTAVAS"></label>
        <label id="u-superid-wrap" hidden>Sign-in ID<input id="u-superid" autocomplete="off" placeholder="e.g. JDOE"></label>
        <label>Name<input id="u-name" required placeholder="Full name"></label>
        <label>Position<input id="u-pos" placeholder="e.g. Teacher III, PIRPA focal"></label>
        <button class="btn primary" type="submit">Add and show PIN</button>
      </form>
      <h2>Accounts you manage (${users.length})</h2>
      ${Object.entries(groups).sort().map(([k, list]) => `<h4>${esc(k)}</h4><div class="scroll"><table class="board stack"><thead><tr><th>Name</th><th>Position</th><th>Sign-in ID</th><th>Last sign-in</th><th>Status</th><th></th></tr></thead><tbody>${list.map(u => `<tr><td><b>${esc(u.name)}</b></td><td>${esc(u.position)}</td><td>${esc(u.scope)}</td><td>${u.lastLogin ? new Date(u.lastLogin).toLocaleDateString('en-PH') : '—'}</td><td>${u.active === false ? '<span class="st st-returned">Off</span>' : '<span class="st st-validated">Active</span>'}</td><td><button class="btn small" data-reset="${esc(u.id)}">Reset PIN</button> <button class="btn small ghost" data-toggle="${esc(u.id)}">${u.active === false ? 'Turn on' : 'Turn off'}</button></td></tr>`).join('')}</tbody></table></div>`).join('')}
      ${Store.mode !== 'demo' ? `<h2>Change my PIN</h2><form id="mypin" class="grid3"><label>Current PIN<input id="p-old" type="password" inputmode="numeric" required></label><label>New 6-digit PIN<input id="p-new" type="password" inputmode="numeric" pattern="\\d{6}" required></label><button class="btn" type="submit">Change PIN</button></form>` : ''}
      ${ses.role === 'division' || ses.role === 'super' ? `<h2>School roster</h2><p class="note">Import or update all schools at once from an Excel or CSV file with columns: <b>School ID, Short name (as written in the templates), Full name, District, Level (ES/IS/SEC)</b>. New schools get a School Head account with a PIN; new districts get a district account. Existing data is kept.</p>
        <label class="drop"><b>Import roster</b> — Excel or CSV<input type="file" id="rfile" accept=".xlsx,.xls,.csv" hidden></label><div id="rlog"></div>
        <p class="note">${r.length} schools in ${new Set(r.map(x => x.district)).size} districts.</p>` : ''}
    </section>`;
    const showPins = (list, title) => { $('#pinbox').innerHTML = `<div class="ok-box"><b>${esc(title)}</b> Give each PIN only to its owner. It will not be shown again.<table class="board">${list.map(x => `<tr><td>${esc(x.name)}</td><td>${esc(x.id || '')}</td><td class="pin">${esc(x.pin)}</td></tr>`).join('')}</table>${list.length > 1 ? '<button class="btn small" id="pinxlsx">Download PIN list (Excel)</button>' : ''}</div>`; window.scrollTo(0, 0);
      if ($('#pinxlsx')) $('#pinxlsx').onclick = () => busy('Preparing…', async () => { await need('exceljs'); const wb = new window.ExcelJS.Workbook(); const ws = wb.addWorksheet('PINs'); ws.addRow(['District', 'Sign-in ID', 'Name', 'PIN']).font = { bold: true }; list.forEach(x => ws.addRow([x.district || '', x.id, x.name, x.pin])); ws.columns.forEach(c => c.width = 28); await saveBlob('PIRPA_PINs_' + new Date().toISOString().slice(0, 10) + '.xlsx', new Blob([await wb.xlsx.writeBuffer()])); }); };
    if ($('#u-scope')) $('#u-scope').onchange = e => { $('#u-superid-wrap').hidden = !e.target.value.startsWith('super|'); $('#u-newdistrict-wrap').hidden = !e.target.value.startsWith('newdistrict|'); };
    $('#adduser').onsubmit = e => { e.preventDefault(); busy('Adding…', async () => { let [role, scope] = $('#u-scope').value.split('|'); if (role === 'super') scope = $('#u-superid').value.trim().toUpperCase(); if (role === 'super' && !scope) throw new Error('Type a sign-in ID for the super admin.'); if (role === 'newdistrict') { role = 'district'; scope = $('#u-newdistrict').value.trim().toUpperCase(); if (!scope) throw new Error('Type the new district’s name.'); } const j = await Store.saveUser({ role, scope, name: $('#u-name').value.trim(), position: $('#u-pos').value.trim() }); await viewAccounts(); showPins([{ name: j.user.name, id: scope, pin: j.pin }], 'Account added.'); }); };
    $('#main').querySelectorAll('[data-reset]').forEach(b => b.onclick = () => busy('Resetting…', async () => { const u = users.find(x => x.id === b.dataset.reset); const j = await Store.resetPin(u.id); showPins([{ name: u.name, id: u.scope, pin: j.pin }], 'New PIN.'); }));
    $('#main').querySelectorAll('[data-toggle]').forEach(b => b.onclick = () => busy('Saving…', async () => { const u = users.find(x => x.id === b.dataset.toggle); await Store.saveUser(Object.assign({}, u, { active: u.active === false })); await viewAccounts(); }));
    if ($('#mypin')) $('#mypin').onsubmit = e => { e.preventDefault(); busy('Saving…', async () => { await Store.changeOwnPin($('#p-old').value, $('#p-new').value); toast('PIN changed'); e.target.reset(); }); };
    if ($('#rfile')) $('#rfile').onchange = e => busy('Importing…', async () => {
      await need('xlsx'); const wb = window.XLSX.read(new Uint8Array(await e.target.files[0].arrayBuffer()), { type: 'array' });
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' }).filter(x => x.some(Boolean));
      const head = rows[0].map(x => String(x).toLowerCase()); const col = (re, d) => { const i = head.findIndex(h => re.test(h)); return i >= 0 ? i : d; };
      const ci = { id: col(/id/, 0), name: col(/short/, 1), full: col(/full|name/, 2), district: col(/district/, 3), levels: col(/level|type/, 4) };
      const body = /id/.test(head.join(' ')) ? rows.slice(1) : rows;
      const list = body.map(x => ({ id: String(x[ci.id]).trim(), name: String(x[ci.name] || x[ci.full]).trim().toUpperCase(), full: String(x[ci.full] || x[ci.name]).trim(), district: String(x[ci.district]).trim().toUpperCase(), levels: (String(x[ci.levels] || 'ES').trim().toUpperCase().match(/ES|IS|SEC|JHS|SHS|NHS/) || ['ES'])[0].replace(/JHS|SHS|NHS/, 'SEC') })).filter(x => /^\d{5,7}$/.test(x.id) && x.district);
      if (!list.length) throw new Error('No rows with a School ID and District were found.');
      const j = await Store.importRoster(list); await viewAccounts(); if (j.pins.length) showPins(j.pins, `${list.length} schools imported, ${j.added} new.`); else toast(`${list.length} schools updated`);
    });
  }

  /* ================================================================ INFO PAGES */
  const CFG = () => window.PIRPA_CONFIG || {};
  /* ---------- Help: picture-style step-by-step guides per role ---------- */
  const GUIDES = {
    school: { label: 'Schools', intro: 'About 20 minutes the first time, 10 minutes in later quarters. Everything saves as you type, so you can stop and continue anytime, even on another day.', steps: [
      ['Open the system', 'Scan the QR code or type the short link in your browser (Chrome is best). It works on a laptop, tablet or phone.', 'Tip: bookmark it or add it to your home screen.'],
      ['Sign in', 'Tap <b>School</b>. Type your 6-digit <b>School ID</b> (or pick your school from the list), then your <b>PIN</b>. Tap <b>Sign in</b>.', 'Forgot your PIN? Your district can give you a new one in a few seconds.'],
      ['Fill in the School profile (first time only)', 'Upload your school logo, type the address, the School Head and PSDS names, and your personnel. Fastest way: copy the Name, Position and Sex columns from your Excel list and paste them into the box.', 'You only do this once. Every quarter uses it.'],
      ['Start: upload your Excel, or skip it', 'Drag your school PIRPA Excel file onto the box, or tap <b>choose a file</b>. Last quarter\'s file works too, as a starting point. Then fill in the date, venue and number of participants of your School PIRPA, and tick what you have (memo, minutes…).', 'No Excel? Just go on to the next step and type the numbers.'],
      ['Performance indicators', 'Open each indicator and type the numbers. Totals compute by themselves. Type <b>0</b> if the answer is zero; leave blank only if you don\'t have the data yet. Then tap <b>Draft characterization &amp; highlights from the numbers</b> and edit the text if you want.', 'The grey line beside each indicator shows last quarter\'s result.'],
      ['Accomplishments &amp; narrative', 'Fill each table: Summary of Accomplishments, WFP/PPAs, Top 3 highlights, good practices, issues and concerns, insights, catch-up plan. Tap <b>+ Add row</b> for more rows, <b>×</b> to remove one.', 'These are the same parts as the division template, in the same order.'],
      ['Photos &amp; captions', 'Add up to 6 photos of your School PIRPA. Captions are written for you; change any word you like.', 'Photos go into the presentation, the M&amp;E tool and the Post-PIRPA report.'],
      ['Check, generate &amp; submit', 'Read the <b>Data checks</b>. Red items must be fixed (tap the fix button or <b>Go there</b>); yellow items are just for review. Download your files, then tap <b>Submit to district</b>.', 'Your district can already see your progress before you submit.']
    ]},
    district: { label: 'Districts', intro: 'For the PSDS and the District PIRPA Coordinator. The board refreshes by itself every 30 seconds.', steps: [
      ['Sign in', 'Tap <b>District</b>, choose your district, type your PIN.', ''],
      ['Watch the board', 'Each school shows its status (Draft, Submitted, Validated, Returned), how complete it is, its data checks, and key numbers. The boxes on top show the district totals.', 'Leave the page open on the day of the deadline to monitor live.'],
      ['Open a school', 'Tap <b>Open</b>. You see everything the school encoded. To encode for a school that cannot, tap <b>Encode on behalf of this school</b>.', ''],
      ['Monitor and validate', 'At the bottom, type your observations and recommendations, then download that school\'s M&amp;E tool and validation checklist (already filled in). Tap <b>Mark as validated</b>, or <b>Return for revision</b> so the school can correct it.', ''],
      ['Choose what goes into the district report', 'Open <b>What goes into the district report</b>. Numbers of all schools are added up automatically. Tick the highlights, good practices, issues and insights you want to present.', 'Until you tick anything, each school\'s first highlight and insight are included.'],
      ['Download the district files', 'Tap <b>District Consolidated Performance Indicators</b> (official Excel, one row per school) and <b>District PIRPA/MEA Presentation</b>. Optional: district M&amp;E tool and Post-PIRPA report.', 'Type the "Prepared by" and presenter names first.'],
      ['Manage school accounts', 'Tap <b>Accounts</b> at the top. Add a PIRPA encoder for a school, reset a forgotten PIN, or turn an account off. A new PIN is shown once; give it only to its owner.', '']
    ]},
    division: { label: 'Division', intro: 'For SMME and division personnel.', steps: [
      ['Sign in', 'Tap <b>Division</b> and type your PIN. View-only accounts (SDS, ASDS, chiefs) see everything and change nothing.', ''],
      ['See all districts', 'The table shows each district\'s submissions, validations and key indicators. Tap <b>Open</b> to see a district\'s board and its schools.', ''],
      ['Download division files', '<b>All schools\' indicators</b> gives one Excel row per school for analysis. <b>Backup</b> saves every record.', ''],
      ['Keep the roster', 'In <b>Accounts</b>, import the list of schools from Excel (School ID, short name, full name, district, level). New schools and districts get accounts and PINs automatically; download the PIN list per district.', ''],
      ['New quarter, new template', 'In <b>Quarter setup</b>, drop the new template to see what the system recognizes. Send it to the system administrator to switch the system to the new quarter.', 'Until then, schools can use the usual Excel; their files import later.']
    ]},
    offline: { label: 'If the system is down', intro: 'Nothing is locked in. Every file the system makes is the official template, so the usual process always works.', steps: [
      ['No internet for a while', 'Keep encoding. Your work is saved on your device ("Saved on this device") and goes up by itself when the internet returns. Use the same device.', ''],
      ['The system cannot be opened', 'Download the blank official template below, fill it in Excel as before, and upload it to the usual link.', ''],
      ['When the system is back', 'School: drop your filled Excel on the <b>Start</b> step. District: drop all school Excel files on the board (<b>Schools submitted Excel files the usual way?</b>). Nothing is encoded twice.', '']
    ]}
  };
  function viewHelp() {
    const cfg = CFG(); const link = cfg.shortUrl || cfg.siteUrl || location.href.replace(/#.*$/, '');
    const tab = S.helpTab || (Store.session ? ({ school: 'school', district: 'district', division: 'division', viewer: 'division' }[Store.session.role] || 'school') : 'school');
    const G = GUIDES[tab];
    $('#main').innerHTML = `<section class="info help2"><h1>How to use PIRPA One-Encode</h1>
      <div class="share"><img src="img/qr.png" alt="QR code to open PIRPA One-Encode" onerror="this.remove()"><div><b>Open it on any device</b><span class="big-link">${esc(link.replace(/^https?:\/\//, ''))}</span><span class="note">Scan the QR code with your phone camera, or type the link.</span></div></div>
      <div class="roles help-tabs" role="tablist">${Object.entries(GUIDES).map(([k, g]) => `<button class="role ${k === tab ? 'on' : ''}" data-ht="${k}" role="tab">${esc(g.label)}</button>`).join('')}</div>
      <p class="lead">${G.intro}</p>
      <ol class="guide">${G.steps.map(([t, d, tip], i) => `<li><span class="gnum">${i + 1}</span><div><h3>${t}</h3><p>${d}</p>${tip ? `<p class="tip">${tip}</p>` : ''}</div></li>`).join('')}</ol>
      ${tab === 'offline' ? `<p><button class="btn primary" id="dl-tpl">Download the blank ${esc(P.PROFILES[S.quarter].label)} template</button></p>` : ''}
      <h2>What the data checks look for</h2>
      <ul class="plain"><li><b>Numbers that cannot be right</b>: more tested than enrolled, more teachers than the school has, grades the school does not offer.</li><li><b>Copied text</b>: another school's name, the wrong quarter, an old year, a date outside the quarter.</li><li><b>Unchanged numbers</b>: the same as last quarter (was the file updated?).</li><li><b>Errors in the template itself</b> (wrong totals) are corrected in every file the system makes.</li></ul>
      <h2>Privacy</h2><p>Only counts are collected, no learner names. A school sees only its own data, a district its schools, the division all.</p>
      <p class="note">Still stuck? See <a href="#support">Support</a>.</p></section>`;
    $('#main').querySelectorAll('[data-ht]').forEach(b => b.onclick = () => { S.helpTab = b.dataset.ht; viewHelp(); });
    if ($('#dl-tpl')) $('#dl-tpl').onclick = () => busy('Preparing…', async () => saveBlob(`Official_PIRPA_Template_${qtag(S.quarter)}.xlsx`, new Blob([await getTemplate(S.quarter)])));
  }
  function viewSupport() {
    setTimeout(() => { const b = document.getElementById('copy-gcash'); if (b) b.onclick = async () => { const n = ((CFG().support || {}).donate || {}).gcash || ''; try { await navigator.clipboard.writeText(n.replace(/\s+/g, '')); toast('GCash number copied: ' + n); } catch (e) { toast('GCash: ' + n); } }; }, 0);
    const sup = CFG().support || {}; const c = sup.contacts || []; const don = sup.donate;
    const heart = '<svg class="donate-heart" viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M12 21.35l-1.45-1.32C5.4 15.36 2 12.28 2 8.5 2 5.42 4.42 3 7.5 3c1.74 0 3.41.81 4.5 2.09C13.09 3.81 14.76 3 16.5 3 19.58 3 22 5.42 22 8.5c0 3.78-3.4 6.86-8.55 11.54L12 21.35z"/></svg>';
    const donateHtml = don ? `<div class="donate" id="donate">${heart}<p class="donate-thanks">${esc(don.thanks || 'Thank you!')}</p><p class="donate-msg">${esc(don.message)}</p>
      <div class="donate-row"><img class="donate-qr" src="${esc(don.qr)}" alt="GCash QR code for ${esc(don.gcash)}"><div class="donate-pay"><small>GCash</small><b class="gcash-num">${esc(don.gcash)}</b><button class="btn" id="copy-gcash" type="button">Copy number</button><p>Scan the QR code or send to the number. Any amount is appreciated.</p></div></div>
      <p class="donate-sign">Salamat! ♥</p></div>` : '';
    $('#main').innerHTML = `<section class="info"><h1>Support</h1>
      <div class="cards">${c.map(x => `<div class="card"><small>${esc(x.who)}</small><b>${esc(x.name)}</b><span>${esc(x.detail)}</span></div>`).join('')}</div>
      ${donateHtml}
      <h2>Quick fixes</h2><dl class="faq">
        <dt>I forgot my PIN.</dt><dd>Ask your PSDS or District PIRPA Coordinator. They can reset it from Accounts in a few seconds.</dd>
        <dt>"Saved on this device — will sync when online".</dt><dd>Your work is safe on this device. Keep the page open or come back later on the same device; it uploads by itself when the internet returns.</dd>
        <dt>A generated file looks wrong.</dt><dd>Open Check, generate &amp; submit and look at the data checks first. If the file is still wrong, send a report below with the file attached to your email.</dd>
        <dt>My Excel file was not read.</dt><dd>Make sure it is the school PIRPA template (any quarter). Other layouts can be encoded in the form.</dd>
      </dl>
      <h2>Report a problem</h2><p class="note">Write what happened; the details below are added for you. Copy the text and send it to the contact above.</p>
      <textarea id="rep" rows="4" placeholder="What were you doing, and what went wrong?" data-ok="1"></textarea>
      <pre id="rep-out" class="rep-out"></pre><button class="btn" id="rep-copy">Copy report</button></section>`;
    const make = () => `${$('#rep').value}\n\n— ${Store.session ? Store.session.name : 'not signed in'} · ${P.PROFILES[S.quarter].label} · ${Store.mode} · ${navigator.userAgent.slice(0, 90)} · ${new Date().toLocaleString('en-PH')}`;
    $('#rep').oninput = () => $('#rep-out').textContent = make(); $('#rep-out').textContent = make();
    $('#rep-copy').onclick = () => navigator.clipboard.writeText(make()).then(() => toast('Copied')).catch(() => toast('Select the text and copy it', true));
  }
  function viewCredits() {
    const t = CFG().thanks || [], gr = CFG().thanksGroup;
    $('#main').innerHTML = `<section class="info credits"><h1>Credits</h1><p class="lead">With thanks to</p>
      <div class="cards">${t.map(x => `<div class="card"><b>${esc(x.name)}</b><span>${esc(x.role)}</span></div>`).join('')}</div>
      ${gr ? `<p class="group">${esc(gr.text)}</p><div class="cards"><div class="card hi"><b>${esc(gr.name)}</b><span>${esc(gr.role)}</span></div></div>` : ''}
      <p class="lead">for their support, testing and early evaluation of the tool.</p>
      <h2>Designed and developed by</h2><div class="card hi"><b>${esc((CFG().designer || {}).name || '')}</b><span>${esc((CFG().designer || {}).title || '')}</span></div>
      <p class="note">Built on Division Memorandum No. 748, s. 2026 and Regional Memorandum No. 167, s. 2023. Open-source libraries: SheetJS, ExcelJS, PptxGenJS, docx, JSZip.</p></section>`;
  }
  function viewAbout() {
    const d = CFG().designer || {};
    const mono = esc((d.name || '').replace(/^(Mr|Ms|Mrs|Dr)\.?\s+/, '').split(/\s+/).filter(w => /^[A-ZÑ]/.test(w)).map(w => w[0]).slice(0, 2).join(''));
    const avatar = d.photo ? `<img class="avatar" src="${esc(d.photo)}" alt="${esc(d.name || '')}" onerror="this.outerHTML='<div class=mono>${mono}</div>'">` : `<div class="mono">${mono}</div>`;
    $('#main').innerHTML = `<section class="info about"><h1>About the designer</h1>
      <div class="about-head">${avatar}<div><b>${esc(d.name || '')}</b><span>${esc(d.title || '')}</span></div></div>
      ${(d.lines || []).map(l => `<p>${esc(l)}</p>`).join('')}
      <p class="credit">${esc(CFG().credit || '')}</p></section>`;
  }

  /* ================================================================ ROUTER */
  async function route() {
    header(); const s = Store.session; stopPoll();
    const page = { '#help': viewHelp, '#support': viewSupport, '#credits': viewCredits, '#about': viewAbout }[location.hash];
    if (page) { page(); window.scrollTo(0, 0); return; }
    if (!s) return viewLogin();
    if (location.hash === '#accounts') return busy('Loading accounts…', viewAccounts);
    await busy('Loading…', async () => {
      if (s.role === 'school') { await loadSchool(s.schoolId); if (S.step === 'start' && !(S.profile.address || S.profile.logo || (S.profile.staff || []).length) && !S.rec.updated) S.step = 'profile'; viewSchool(); }
      else if (s.role === 'district') { await loadDistrict(s.district); viewDistrict(s.district); }
      else { if (S.district) { await loadDistrict(S.district); viewDistrict(S.district, true); } else await viewDivision(); }
    });
  }
  function boot() {
    // demo seed: Camanci Sur's real Q3 data
    if (Store.mode === 'demo' && window.PIRPA_SEED && !localStorage.getItem('pirpa:seeded')) { Store.importAll(window.PIRPA_SEED); try { localStorage.setItem('pirpa:seeded', '1'); } catch (e) { } }
    $('#hdr-q').onchange = e => { S.quarter = e.target.value; S.step = 'start'; route(); };
    $('#hdr-out').onclick = () => { Store.logout(); S.district = null; S.editingFor = null; if (location.hash) location.hash = ''; route(); };
    $('#hdr-help').onclick = () => { location.hash = location.hash === '#help' ? '' : 'help'; };
    $('#hdr-acc').onclick = () => { location.hash = location.hash === '#accounts' ? '' : 'accounts'; };
    window.addEventListener('hashchange', route);
    Store.onChange(() => header());
    window.addEventListener('online', () => Store.flushOutbox().then(header).catch(() => { }));
    route();
  }
  boot();
}
