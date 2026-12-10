/* =====================================================================
   STORE — one API for three situations:
   • ONLINE  : Google Apps Script backend (Google Sheet + Drive), shared by
               school, district and division in real time (polling).
   • OFFLINE : backend unreachable → saved on this device, queued, synced later.
   • DEMO    : no backend configured → everything stays in this browser.
   Every save also writes to this device first, so nothing is lost.
   ===================================================================== */
(function (g) {
  const P = g.PIRPA;
  const URL_ = (g.PIRPA_CONFIG && g.PIRPA_CONFIG.backendUrl) || '';
  const LS = (() => { try { const t = '__t'; g.localStorage.setItem(t, t); g.localStorage.removeItem(t); return g.localStorage; } catch (e) { const m = {}; return { getItem: k => (k in m ? m[k] : null), setItem: (k, v) => { m[k] = String(v); }, removeItem: k => { delete m[k]; }, key: i => Object.keys(m)[i], get length() { return Object.keys(m).length; } }; } })();
  const get = (k, d) => { try { const v = LS.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } };
  const put = (k, v) => { try { LS.setItem(k, JSON.stringify(v)); } catch (e) { /* storage full: still in memory */ } };
  const key = (sid, q) => `pirpa:rec:${sid}:${q}`;
  let session = get('pirpa:session', null);
  const lastSent = {};
  let online = !!URL_;
  const listeners = [];
  const emit = s => listeners.forEach(f => { try { f(s); } catch (e) { } });

  async function api(action, payload) {
    if (!URL_) throw new Error('No backend configured');
    const body = JSON.stringify(Object.assign({ action, token: session && session.token }, payload || {}));
    const ctl = new AbortController(); const tm = setTimeout(() => ctl.abort(), 25000);
    try {
      // keepalive lets this request finish even if the tab is closed or navigated away right
      // after it's sent (e.g. the save fired from beforeunload) — without it the browser can
      // simply drop the in-flight request, so a last-second edit never reaches the server.
      // browsers refuse keepalive requests over 64 KB (photos, logos, long records), so only small saves use it
      const res = await fetch(URL_, { method: 'POST', body, headers: { 'Content-Type': 'text/plain;charset=utf-8' }, redirect: 'follow', signal: ctl.signal, keepalive: body.length < 60000 });
      const j = await res.json();
      if (!j.ok) throw Object.assign(new Error(j.error || 'Server error'), { server: true });
      online = true; emit({ online: true }); return j;
    } catch (e) {
      if (!e.server) { online = false; emit({ online: false }); }
      throw e;
    } finally { clearTimeout(tm); }
  }

  function localRecords() {
    const out = [];
    for (let i = 0; i < LS.length; i++) { const k = LS.key(i); if (k && k.startsWith('pirpa:rec:')) { const r = get(k); if (r) out.push(r); } }
    return out;
  }
  function roster() { return get('pirpa:roster', null) || P.ROSTER; }
  function demoUsers() { return P.ROSTER.map(r => ({ id: 'U' + r.id, role: 'school', scope: r.id, name: 'School Head – ' + r.name, position: 'School Head', active: true, lastLogin: '' })).concat([{ id: 'UD1', role: 'district', scope: 'NUMANCIA', name: 'District of Numancia', position: 'Public Schools District Supervisor', active: true }, { id: 'UA1', role: 'division', scope: 'AKLAN', name: 'SMME – Division PIRPA Admin', position: 'Senior Education Program Specialist', active: true }]); }

  async function flushOutbox() {
    const box = get('pirpa:outbox', []); if (!box.length || !URL_) return 0;
    const left = [];
    for (const k of box) { const r = get(k); if (!r) continue; try { const j = await api('saveRecord', { record: r }); r.updated = j.updated || r.updated; r.synced = true; put(k, r); } catch (e) { left.push(k); if (!e.server) { left.push(...box.slice(box.indexOf(k) + 1)); break; } } }
    put('pirpa:outbox', Array.from(new Set(left))); emit({ pending: left.length }); return box.length - left.length;
  }

  const Store = {
    get mode() { return URL_ ? (online ? 'online' : 'offline') : 'demo'; },
    get session() { return session; },
    pending: () => get('pirpa:outbox', []).length,
    onChange: f => listeners.push(f),
    roster,
    districts: () => get('pirpa:districts', []),
    async loadPublicRoster() { if (!URL_) return roster(); try { const j = await api('publicRoster', {}); put('pirpa:roster', j.roster); put('pirpa:districts', j.districts || []); } catch (e) { } return roster(); },
    async login(o) {
      if (URL_) {
        try { const j = await api('login', o); session = j.session; if (j.roster) put('pirpa:roster', j.roster); put('pirpa:session', session); return session; }
        catch (e) { if (e.server) throw e; /* offline: allow last session on this device */ const last = get('pirpa:session', null); if (last && last.role === o.role && (last.schoolId === o.id || last.district === o.id)) { session = last; return session; } throw new Error('Cannot reach the server. You can keep working offline only on a device where you have signed in before — or use the usual Excel process (download the template from the Help tab).'); }
      }
      const r = roster();
      if (o.role === 'school') { const s = r.find(x => x.id === o.id); if (!s) throw new Error('School not found'); session = { role: 'school', schoolId: s.id, district: s.district, name: s.full, schoolName: s.full }; }
      else if (o.role === 'district') session = { role: 'district', district: o.id, name: 'District of ' + o.id };
      else session = { role: 'division', name: 'Schools Division of Aklan' };
      put('pirpa:session', session); return session;
    },
    logout() { session = null; LS.removeItem('pirpa:session'); },
    async getRecord(schoolId, quarter) {
      const local = get(key(schoolId, quarter), null);
      if (URL_) {
        try {
          const j = await api('getRecord', { schoolId, quarter }); const remote = j.record;
          // Only let the server copy replace what's on this device when this device has
          // no edits still waiting to go up (local.synced) and the server copy isn't older.
          // A record with unsynced local edits must never be overwritten here, or whatever
          // the person just typed — but hadn't gone up yet — would quietly disappear.
          if (remote && (!local || (local.synced && (remote.updated || '') >= (local.updated || '')))) { put(key(schoolId, quarter), Object.assign(remote, { synced: true })); return remote; }
        } catch (e) { if (e.server) throw e; }
      }
      return local;
    },
    async saveRecord(rec, opts) {
      const k = key(rec.schoolId, rec.quarter);
      const sig = JSON.stringify(Object.assign({}, rec, { updated: 0, synced: 0 }));
      if (URL_ && lastSent[k] === sig && !(opts && opts.force)) return { ok: true, where: 'server' };
      rec.updated = new Date().toISOString(); rec.synced = false; put(k, rec);
      if (!URL_) return { ok: true, where: 'device' };
      if (opts && opts.localOnly) { const box = get('pirpa:outbox', []); if (!box.includes(k)) box.push(k); put('pirpa:outbox', box); emit({ pending: box.length }); return { ok: true, where: 'device' }; }
      try { const j = await api('saveRecord', { record: rec }); lastSent[k] = sig; rec.synced = true; rec.updated = j.updated || rec.updated; put(k, rec); flushOutbox(); return { ok: true, where: 'server' }; }
      catch (e) { if (e.server) throw e; const box = get('pirpa:outbox', []); if (!box.includes(k)) box.push(k); put('pirpa:outbox', box); emit({ pending: box.length }); return { ok: true, where: 'device' }; }
    },
    async listRecords(filter) {
      filter = filter || {};
      if (URL_) { try { const j = await api('listRecords', filter); j.records.forEach(r => { const lk = key(r.schoolId, r.quarter); const loc = get(lk); if (!loc || loc.synced) put(lk, Object.assign(r, { synced: true })); }); return j.records; } catch (e) { if (e.server) throw e; } }
      return localRecords().filter(r => !String(r.quarter).startsWith('PHOTOS') && (filter.quarter ? r.quarter === filter.quarter : r.quarter !== 'PROFILE') && (!filter.district || r.district === filter.district));
    },
    async uploadFile(rec, name, blob) {
      if (!URL_ || !online) return null;
      const b64 = await new Promise(res => { const fr = new FileReader(); fr.onload = () => res(String(fr.result).split(',')[1]); fr.readAsDataURL(blob); });
      const j = await api('uploadFile', { schoolId: rec.schoolId, school: rec.school, district: rec.district, quarter: rec.quarter, name, mime: blob.type || 'application/octet-stream', data: b64 });
      return j;
    },
    async getFile(schoolId, quarter, id) {
      if (!URL_) return null;
      const j = await api('getFile', { schoolId, quarter, id }); const bin = atob(j.data), u = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      return { name: j.name, blob: new Blob([u], { type: j.mime }) };
    },
    flushOutbox,
    async deleteRecord(schoolId, quarter) { LS.removeItem(key(schoolId, quarter)); if (URL_) { try { await api('deleteRecord', { schoolId, quarter }); } catch (e) { } } },
    exportAll() { return localRecords(); },
    /* ---- school profile (logo, address, staff): one per school, all quarters ---- */
    async getProfile(schoolId) { return (await this.getRecord(schoolId, 'PROFILE')) || { schoolId, quarter: 'PROFILE', logo: '', address: '', email: '', contact: '', motto: '', staff: [], venue: '', psds: '', psdsPos: 'Public Schools District Supervisor' }; },
    async saveProfile(p) { return this.saveRecord(p); },
    /* ---- photos: separate record so lists stay light; any device can rebuild the deck ---- */
    async getPhotos(schoolId, quarter) {
      const lk = `pirpa:photos:${schoolId}:${quarter}`;
      if (URL_) { try { const j = await api('getPhotos', { schoolId, quarter }); const local = get(lk, null);
        // photos that never reached the server (e.g. a failed upload) stay on this device and are sent up again
        if ((!j.photos || !j.photos.length) && local && local.length) { this.savePhotos({ schoolId, quarter }, local).catch(() => {}); return local; }
        put(lk, j.photos); return j.photos; } catch (e) { if (e.server) throw e; } }
      return get(lk, null) || ((get(key(schoolId, 'PHOTOS:' + quarter), {}) || {}).photos) || [];
    },
    async savePhotos(rec, photos) {
      put(`pirpa:photos:${rec.schoolId}:${rec.quarter}`, photos);
      if (!URL_) return { ok: true, where: 'device' };
      try { await api('savePhotos', { schoolId: rec.schoolId, quarter: rec.quarter, photos }); return { ok: true, where: 'server' }; }
      catch (e) { if (e.server) throw e; return { ok: true, where: 'device' }; }
    },
    /* ---- accounts ---- */
    async listUsers() {
      if (URL_) return (await api('listUsers', {})).users;
      const all = get('pirpa:users', null) || demoUsers(); put('pirpa:users', all);
      const s = session || {}; return all.filter(u => s.role === 'division' || (s.role === 'district' && ((u.role === 'school' && (roster().find(x => x.id === u.scope) || {}).district === s.district) || (u.role === 'district' && u.scope === s.district))) || (s.role === 'school' && u.role === 'school' && u.scope === s.schoolId));
    },
    async saveUser(u) {
      if (URL_) return api('saveUser', { user: u });
      const all = get('pirpa:users', null) || demoUsers(); let pin;
      if (u.id) { const i = all.findIndex(x => x.id === u.id); all[i] = Object.assign(all[i], u); } else { u.id = 'U' + Math.random().toString(16).slice(2, 10); u.active = true; pin = String(Math.floor(100000 + Math.random() * 900000)); all.push(u); }
      put('pirpa:users', all); return { user: u, pin };
    },
    async resetPin(id) { if (URL_) return api('resetPin', { id }); return { pin: String(Math.floor(100000 + Math.random() * 900000)) }; },
    async changeOwnPin(oldPin, newPin) { if (URL_) return api('changeOwnPin', { oldPin, newPin }); return {}; },
    async importRoster(rows) {
      if (URL_) { const j = await api('importRoster', { rows }); put('pirpa:roster', j.roster); return j; }
      const cur = roster().slice(); const pins = [];
      rows.forEach(r => { const i = cur.findIndex(x => x.id === r.id); const v = { id: r.id, name: r.name, full: r.full, district: String(r.district).toUpperCase(), levels: r.levels || 'ES' }; if (i >= 0) cur[i] = v; else { cur.push(v); pins.push({ id: r.id, name: r.full, district: v.district, pin: String(Math.floor(100000 + Math.random() * 900000)) }); } });
      put('pirpa:roster', cur); return { added: pins.length, pins, roster: cur };
    },
    importAll(list) { list.forEach(r => put(key(r.schoolId, r.quarter), r)); }
  };
  if (URL_) setInterval(() => { if (get('pirpa:outbox', []).length) flushOutbox().catch(() => { }); }, 60000);
  g.PIRPA.Store = Store;
})(typeof window !== 'undefined' ? window : globalThis);
