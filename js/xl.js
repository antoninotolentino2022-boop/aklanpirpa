/* =====================================================================
   TEMPLATE MAPPER — reads any school/district PIRPA Excel (SheetJS) and
   fills the official template (ExcelJS) by finding LABELS, not cells.
   Works with the Q3 and Q4 2026 templates whose rows and sheets differ.
   ===================================================================== */
(function (g) {
  const P = g.PIRPA;
  const colIdx = L => L.split('').reduce((s, c) => s * 26 + c.charCodeAt(0) - 64, 0); // 'A'->1
  const isTotal = v => typeof v === 'string' && /^\s*(grand\s+)?total\b/i.test(v);
  const txt = v => (v == null ? '' : (typeof v === 'object' && v.richText) ? v.richText.map(r => r.text).join('') : (typeof v === 'object' && 'result' in v) ? v.result : v);
  const HEADER_WORDS = /^(male|female|total|bosy|mosy|eosy|target|enrol|school|district|grade|low emerging|high|proficient|\d+%|≤)/i;

  /* ---------------------------------------------------------- READER */
  function findSheetName(names, patterns) {
    for (const re of patterns) { const n = names.find(x => re.test(x)); if (n) return n; }
    return null;
  }
  function aoa(ws) { return g.XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true }); }

  function locateTable(rows, schools) {
    // header row = first row with a cell exactly "School"
    for (let r = 0; r < Math.min(rows.length, 25); r++) {
      const row = rows[r] || [];
      for (let c = 0; c < Math.min(row.length, 6); c++) if (typeof row[c] === 'string' && /^\s*school\s*$/i.test(row[c])) return { header: r, nameCol: c };
    }
    // fallback (e.g. MOOE sheet has no "School" header): first row naming a roster school
    for (let r = 0; r < Math.min(rows.length, 30); r++) {
      const row = rows[r] || [];
      for (let c = 0; c < 4; c++) if (typeof row[c] === 'string' && (schools || P.ROSTER).some(s => [s.name, s.full].some(x => x && P.norm(x) === P.norm(row[c])))) return { header: r - 1, nameCol: c };
    }
    return null;
  }

  // Returns [{name, values:{key:val}}] for each data row of a KPI sheet
  function readKpiRows(rows, def, schools) {
    const loc = locateTable(rows, schools); if (!loc) return [];
    const start = colIdx(def.startCol) - 1, out = [];
    for (let r = loc.header + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      if (row.slice(0, loc.nameCol + 1).some(isTotal)) break;
      const name = row[loc.nameCol];
      const first = row[start];
      if (typeof name === 'string' && HEADER_WORDS.test(name)) continue;
      if (typeof first === 'string' && HEADER_WORDS.test(first) && !name) continue;
      const values = {}; let any = false;
      def.keys.forEach((k, i) => {
        if (k === '_') return;
        let v = row[start + i];
        if (v == null || v === '') return;
        if (!P.TEXT_KEYS[k]) { if (typeof v === 'string') { const t = v.replace(/[₱,\s]/g, ''); if (t === '' || isNaN(+t)) return; v = +t; } }
        values[k] = v; if (v !== 0 && v !== '0') any = true;
      });
      out.push({ name: typeof name === 'string' ? name.trim() : '', values, any: any || Object.keys(values).length > 0 });
    }
    return out;
  }

  // Notes under each KPI sheet (Characterization / Issues / Hindering / Actions / Facilitating / Highlights)
  function readKpiNotes(rows, schoolName) {
    const notes = {}; const L = [['charac', /^CHARACTERIZATION/i], ['issues', /^Issues/i], ['facilitating', /^Facilitating/i], ['highlights', /^Highlights/i]];
    for (let r = 0; r < rows.length; r++) {
      const a = rows[r] && rows[r][0]; if (typeof a !== 'string') continue;
      const hit = L.find(([, re]) => re.test(a.trim())); if (!hit) continue;
      const row = rows[r];
      const hindCol = row.findIndex(v => typeof v === 'string' && /^Hindering/i.test(v));
      const actCol = row.findIndex(v => typeof v === 'string' && /^Actions/i.test(v));
      // look at following rows: either "SCHOOL NAME" rows (district) or free text (school file)
      for (let k = r + 1; k < Math.min(rows.length, r + 16); k++) {
        const rr = rows[k] || []; const a2 = rr[0];
        if (typeof a2 === 'string' && (/^Note:/i.test(a2) || L.some(([, re]) => re.test(a2.trim())) || /^Prepared/i.test(a2))) break;
        const rest = rr.slice(1).filter(v => v != null && v !== '').map(String);
        let isRowOfSchool = typeof a2 === 'string' && P.sameSchool(a2, schoolName);
        const looksLikeOtherSchool = typeof a2 === 'string' && P.ROSTER.some(s => P.sameSchool(a2, s.name)) && !isRowOfSchool;
        if (looksLikeOtherSchool) continue;
        if (hit[0] === 'issues') {
          const issue = isRowOfSchool ? (rr[1] || '') : (rr[0] || '');
          if (issue) notes.issues = (notes.issues ? notes.issues + '\n' : '') + issue;
          if (hindCol > 0 && rr[hindCol]) notes.hindering = (notes.hindering ? notes.hindering + '\n' : '') + rr[hindCol];
          if (actCol > 0 && rr[actCol]) notes.actions = (notes.actions ? notes.actions + '\n' : '') + rr[actCol];
        } else {
          const t = isRowOfSchool ? rest.join(' ') : [a2, ...rest].filter(Boolean).join(' ');
          if (t && String(t).trim()) notes[hit[0]] = (notes[hit[0]] ? notes[hit[0]] + '\n' : '') + String(t).trim();
        }
      }
    }
    return notes;
  }

  function findTitleRow(rows, re, from) {
    for (let r = from || 0; r < rows.length; r++) {
      const row = rows[r] || [];
      for (let c = 0; c < 3; c++) if (typeof row[c] === 'string' && re.test(row[c].trim())) return r;
    }
    return -1;
  }
  const SECTION_END = /^([A-K]\.\s*\S|\*|Prepared by|Total$|Noted)/i;
  const SEC_HEADER = /(target|kra|output|practice|reason|insight|physical|operational|indicator|accomplish|gaps|suggestion|srategic|strategic|ppas|activit|total number|result|benefit|contribution|expected|delay|action plan|in-?charge|movs?$|status|factors|financial|program|policy issue|management decision)/i;
  const headerish = vals => vals.length && vals.every(v => typeof v === 'string' && v.length < 90) && vals.filter(v => SEC_HEADER.test(v)).length * 2 >= vals.length;

  function sectionBounds(rows, title, mapping) {
    const cols = Object.values(mapping).map(L => colIdx(L) - 1);
    let start = title + 1;
    for (let k = 0; k < 3 && start < rows.length; k++) {
      const row = rows[start] || [];
      const vals = cols.map(c => row[c]).filter(v => v != null && v !== '');
      if (headerish(vals)) start++;
      else if (!vals.length && k === 0 && (row.some(v => typeof v === 'string' && SEC_HEADER.test(v)))) start++;
      else break;
    }
    let end = start;
    while (end < rows.length) {
      const a = (rows[end] || [])[0];
      if (end > start - 1 && typeof a === 'string' && SECTION_END.test(a.trim())) break;
      end++;
    }
    return { start, end: end - 1 };
  }

  function readSections(rows, profile) {
    const out = {};
    profile.sections.forEach(([sid, re, mapping]) => {
      const t = findTitleRow(rows, re); if (t < 0) return;
      const { start, end } = sectionBounds(rows, t, mapping);
      const list = [];
      for (let r = start; r <= end; r++) {
        const row = rows[r] || []; const o = {}; let any = false;
        for (const [f, L] of Object.entries(mapping)) { const v = row[colIdx(L) - 1]; if (v != null && v !== '') { o[f] = typeof v === 'number' ? v : String(v).trim(); any = true; } }
        if (any) list.push(o);
      }
      if (list.length) out[sid] = list;
    });
    return out;
  }

  function readSignatories(rows) {
    const p = {};
    for (let r = 0; r < rows.length; r++) {
      const a = rows[r] && rows[r][0];
      if (typeof a !== 'string') continue;
      if (/^Prepared by/i.test(a) || /^Noted/i.test(a)) {
        for (let k = r + 1; k < r + 6 && k < rows.length; k++) {
          const v = rows[k] && rows[k][0];
          if (typeof v === 'string' && v.trim() && !/^(SH|PSDS|Position|Date)/i.test(v.trim())) {
            const pos = (rows[k + 1] && (rows[k + 1][1] || rows[k + 1][0])) || '';
            if (/^Prepared/i.test(a)) { p.head = p.head || v.trim(); if (pos && !/^Position|^Date/i.test(pos)) p.headPos = p.headPos || String(pos).trim(); }
            else { p.psds = p.psds || v.trim(); if (pos && !/^Position|^Date/i.test(pos)) p.psdsPos = p.psdsPos || String(pos).trim(); }
            break;
          }
        }
      }
    }
    return p;
  }

  /**
   * Import a school's (or district's) PIRPA workbook.
   * Returns { schools: { [rosterName]: partialRecord }, detected: {profileId, schoolName}, log: [] }
   */
  function importWorkbook(buf, opts) {
    opts = opts || {};
    const wb = g.XLSX.read(buf, { type: 'array', cellFormula: false });
    const names = wb.SheetNames, log = [];
    // which quarter template is this?
    let profileId = opts.profileId;
    if (!profileId) {
      const dash = names.find(n => /KPIs Dashboard/i.test(n)) || '';
      const m = dash.match(/Q(\d)/i);
      profileId = m ? Object.keys(P.PROFILES).find(k => P.PROFILES[k].q === +m[1]) : P.CURRENT;
      profileId = profileId || P.CURRENT;
    }
    const profile = P.PROFILES[profileId];
    // school name from dashboard
    let fileSchool = '';
    names.forEach(n => aoa(wb.Sheets[n]).slice(0, 12).forEach(row => (row || []).forEach((v, i) => { if (typeof v === 'string' && /^Name of School:?\s*$/i.test(v) && row[i + 1]) fileSchool = fileSchool || String(row[i + 1]); })));
    const target = opts.school ? [opts.school] : (opts.roster && opts.roster.length ? opts.roster : P.ROSTER); // live roster when given, so every district's files match
    const res = {};
    const recFor = s => (res[s.name] = res[s.name] || { kpi: {}, notes: {}, sections: {}, people: {} });

    for (const [id, def] of Object.entries(P.KPIS)) {
      const sn = findSheetName(names, def.sheet);
      if (!sn) { if (profile.kpis.includes(id)) log.push(`No "${def.title}" sheet found in the file.`); continue; }
      const rows = aoa(wb.Sheets[sn]);
      const data = readKpiRows(rows, def, target);
      if (id === 'crla') { const pm = sn.match(/BOSY|MOSY|EOSY/i); if (pm && pm[0].toUpperCase() !== profile.period) log.push(`CRLA sheet is ${pm[0].toUpperCase()}; this quarter expects ${profile.period}.`); }
      for (const s of target) {
        const exact = d => d.name && [s.name, s.full].some(x => x && P.norm(x) === P.norm(d.name));
        let row = data.find(exact) || data.find(d => d.name && (P.sameSchool(d.name, s.name) || (s.full && P.sameSchool(d.name, s.full)))) || (fileSchool && P.sameSchool(fileSchool, s.name) ? data.find(d => d.name && P.sameSchool(d.name, fileSchool)) : null);
        if (!row && opts.school) {
          // single-school file: use the only named row, else first row with data
          const named = data.filter(d => d.name);
          row = (named.length === 1 ? named[0] : null) || data.find(d => d.any && Object.keys(d.values).length);
        }
        if (row && Object.keys(row.values).length) {
          const r = recFor(s); r.kpi[id] = row.values;
          const nt = readKpiNotes(rows, opts.school ? (row.name || s.name) : s.name);
          if (Object.keys(nt).length) r.notes[id] = nt;
        }
      }
    }
    // narrative sheet + signatories (single-school import only)
    if (opts.school) {
      const pats = [profile.narrativeSheet].concat(Object.values(P.PROFILES).map(p => p.narrativeSheet)).flat();
      const nsn = findSheetName(names, pats);
      const r = recFor(opts.school);
      if (nsn) {
        // try every profile's section map; keep the one that finds the most
        let best = {}, bestN = 0;
        for (const p of [profile].concat(Object.values(P.PROFILES))) {
          const s = readSections(aoa(wb.Sheets[nsn]), p); const c = Object.values(s).reduce((a, b) => a + b.length, 0);
          if (c > bestN) { best = s; bestN = c; }
        }
        r.sections = best;
        Object.assign(r.people, readSignatories(aoa(wb.Sheets[nsn])));
      } else log.push('No narrative/accomplishment sheet found — encode highlights, issues and insights in the form.');
      const cn = findSheetName(names, profile.catchupSheet || [/Catch\s*Up/i]);
      if (cn && !(r.sections.catchup || []).length) {
        const rows = aoa(wb.Sheets[cn]); const h = rows.findIndex(row => row && typeof row[0] === 'string' && /^Output Indicators/i.test(row[0]));
        if (h >= 0) { const list = []; for (let k = h + 1; k < rows.length; k++) { const row = rows[k] || []; if (typeof row[0] === 'string' && /^Prepared/i.test(row[0])) break; if (row.slice(0, 5).some(v => v != null && v !== '')) list.push({ indicator: row[0] || '', target: row[1] || '', reason: row[2] || '', action: row[3] || '', incharge: row[4] || '' }); } if (list.length) r.sections.catchup = list; }
      }
      if (!Object.keys(r.people).length) names.forEach(n => Object.assign(r.people, Object.assign(readSignatories(aoa(wb.Sheets[n])), r.people)));
    }
    return { schools: res, detected: { profileId, schoolName: fileSchool }, log };
  }

  /* ---------------------------------------------------------- WRITER (ExcelJS, preserves the official formatting) */
  const isFormula = c => c.value && typeof c.value === 'object' && ('formula' in c.value || 'sharedFormula' in c.value);
  const isSlave = c => c.isMerged && c.master && c.master.address !== c.address;
  function setVal(ws, r, c, v) {
    const cell = ws.getCell(r, c);
    if (isFormula(cell) || isSlave(cell)) return false;
    cell.value = (v === '' || v == null) ? null : v; return true;
  }
  function wsFind(wb, patterns) { for (const re of patterns) { const w = wb.worksheets.find(x => re.test(x.name)); if (w) return w; } return null; }
  function cellText(ws, r, c) { return String(txt(ws.getCell(r, c).value) || '').trim(); }

  /* ---------- grow a school table: insert rows like Excel does (shift refs in every sheet, move merges, copy the row's look) ---------- */
  const colNum = L => L.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  function plainFormulas(wb) { // shared formulas don't survive row moves: turn them into ordinary ones first
    wb.eachSheet(w => w.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, c => {
      const v = c.value; if (!v || typeof v !== 'object') return;
      if ('sharedFormula' in v || ('formula' in v && (v.shareType || v.ref))) { const f = c.formula; if (f) c.value = { formula: f, result: v.result }; }
    })));
  }
  // rewrite one formula: refs to sheet `target` at row >= pos move down n; a range ending on the table's last row grows with it
  function shiftFormula(f, homeIsTarget, targetName, pos, n, tableStart) {
    const quoted = targetName.replace(/'/g, "''");
    return f.split(/("(?:[^"]|"")*")/).map((part, i) => i % 2 ? part : part.replace(/((?:'(?:[^']|'')+'|[A-Za-z0-9_.]+)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\w(!])/g,
      (m, sheet, d1, c1, d2, r1, d3, c2, d4, r2) => {
        if (sheet) { const nm = sheet.slice(0, -1).replace(/^'|'$/g, ''); if (nm.replace(/''/g, "'") !== targetName && nm !== quoted) return m; }
        else if (!homeIsTarget) return m;
        let a = +r1, b = r2 != null ? +r2 : null;
        if (b == null) { if (a >= pos) a += n; return (sheet || '') + d1 + c1 + d2 + a; }
        if (a >= pos) { a += n; b += n; } else if (b >= pos || (b === pos - 1 && a >= tableStart)) b += n;
        return (sheet || '') + d1 + c1 + d2 + a + ':' + d3 + c2 + d4 + b;
      })).join('');
  }
  function growRows(ws, pos, n, tableStart) {
    const wb = ws.workbook || ws._workbook; if (!n || !wb) return;
    plainFormulas(wb);
    const merges = Object.values(ws._merges || {}).filter(Boolean).map(m => m.range || (m.tl + ':' + m.br));
    const moved = [];
    merges.forEach(rg => { const [a, b] = rg.split(':'); const ra = +a.replace(/\D/g, ''), rb = +b.replace(/\D/g, '');
      if (rb >= pos) { ws.unMergeCells(rg); moved.push([a.replace(/\d/g, ''), ra >= pos ? ra + n : ra, b.replace(/\d/g, ''), rb + n]); } });
    const src = pos - 1, srcRow = ws.getRow(src);
    ws.spliceRows(pos, 0, ...Array.from({ length: n }, () => []));
    wb.eachSheet(w => { const home = w === ws; w.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, c => {
      const v = c.value; if (v && typeof v === 'object' && v.formula) c.value = { formula: shiftFormula(v.formula, home, ws.name, pos, n, tableStart) };
    })); });
    moved.forEach(([ca, ra, cb, rb]) => { try { ws.mergeCells(ca + ra + ':' + cb + rb); } catch (e) { } });
    const proto = ws.getRow(src); // the last data row (unchanged position) is the pattern for the new rows
    for (let k = 1; k <= n; k++) {
      const row = ws.getRow(src + k); if (proto.height) row.height = proto.height;
      proto.eachCell({ includeEmpty: true }, (pc, col) => {
        const c = row.getCell(col); c.style = JSON.parse(JSON.stringify(pc.style || {}));
        const v = pc.value;
        if (v && typeof v === 'object' && v.formula) c.value = { formula: v.formula.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(!])/g, (m, d1, cl, d2, r) => d2 ? m : d1 + cl + (+r === src ? src + k : +r)) };
      });
    }
  }

  function wsTable(ws, def) {
    let header = -1, nameCol = -1;
    for (let r = 1; r <= 25 && header < 0; r++) for (let c = 1; c <= 6; c++) if (/^\s*school\s*$/i.test(cellText(ws, r, c))) { header = r; nameCol = c; break; }
    if (header < 0) {
      for (let r = 1; r <= 30 && header < 0; r++) for (let c = 1; c <= 4; c++) { const v = cellText(ws, r, c); if (v && P.ROSTER.some(s => P.sameSchool(v, s.name))) { header = r - 1; nameCol = c; break; } }
      if (header < 0) return null;
    }
    const sc = colIdx(def.startCol);
    let start = header + 1;
    while (start < header + 6) {
      const cell = ws.getCell(start, sc); const v = txt(cell.value);
      if (isSlave(cell) || (typeof v === 'string' && v.trim())) { start++; continue; }
      break;
    }
    let end = start;
    while (end < start + 200) {
      const a = cellText(ws, end, 1), b = cellText(ws, end, nameCol);
      if (isTotal(a) || isTotal(b)) break; end++;
    }
    return { header, nameCol, start, end: end - 1, sc };
  }

  function writeKpiSheet(ws, def, id, recs, mode, district) {
    let t = wsTable(ws, def); if (!t) return `Could not find the school table in sheet "${ws.name}".`;
    if (mode === 'district' && recs.length > t.end - t.start + 1) { growRows(ws, t.end + 1, recs.length - (t.end - t.start + 1), t.start); t = wsTable(ws, def); } // more schools than template rows
    const rows = []; for (let r = t.start; r <= t.end; r++) rows.push(r);
    const assigned = new Map(); const free = [];
    rows.forEach(r => { const nm = cellText(ws, r, t.nameCol); const rec = recs.find(x => P.sameSchool(nm, x.school)); if (rec && !assigned.has(rec.school)) assigned.set(rec.school, r); else free.push(r); });
    recs.forEach(rec => { if (!assigned.has(rec.school) && free.length) assigned.set(rec.school, free.shift()); });
    const lost = recs.filter(r => !assigned.has(r.school)).map(r => r.school);
    // clear rows not used
    free.forEach(r => { if (t.nameCol > 1) setVal(ws, r, t.nameCol, null); def.keys.forEach((k, i) => { if (k !== '_') setVal(ws, r, t.sc + i, null); }); });
    if (t.nameCol > 1 && rows.length) setVal(ws, rows[0], t.nameCol - (t.nameCol === 3 ? 1 : 1), district);
    for (const rec of recs) {
      const r = assigned.get(rec.school); if (!r) continue;
      setVal(ws, r, t.nameCol, mode === 'school' ? rec.schoolFull.toUpperCase() : rec.school);
      const vals = (rec.kpi && rec.kpi[id]) || {};
      def.keys.forEach((k, i) => { if (k === '_') return; let v = vals[k]; if (v == null || v === '') v = P.TEXT_KEYS[k] ? null : 0; setVal(ws, r, t.sc + i, v); });
    }
    writeKpiNotes(ws, id, recs, mode);
    repairSheet(ws, t, def, id);
    if (mode === 'district') for (let r = t.end + 1; r <= t.end + 3; r++) for (let c = 1; c <= 12; c++) if (/^TOTAL Number of Schools/i.test(cellText(ws, r, c))) setVal(ws, r + 1, c, recs.length); // the % formula divides by it
    return lost.length ? `Sheet "${ws.name}": no room for ${lost.join(', ')} (add rows in the template).` : null;
  }

  const colL = c => { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
  /* Corrects errors carried by the released template: every TOTAL-row formula becomes a plain SUM of the
     school rows (fixes shifted totals and self-referencing totals), and blank period headers are labelled. */
  function repairSheet(ws, t, def, id) {
    const tr = t.end + 1, last = Math.min(Math.max(ws.columnCount, t.sc + def.keys.length), 140);
    for (let c = t.sc; c <= last; c++) {
      const cell = ws.getCell(tr, c); if (isSlave(cell)) continue;
      const inRange = c < t.sc + def.keys.length;
      if (isFormula(cell) || (inRange && (cell.value == null || typeof cell.value === 'number'))) { const L = colL(c); cell.value = { formula: `SUM(${L}${t.start}:${L}${t.end})` }; }
    }
    if (id === 'rma' || id === 'philEng' || id === 'philFil') {
      for (let r = t.header; r < t.start; r++) for (let c = t.sc; c < t.sc + def.keys.length; c++) {
        if (!/^BOSY$/i.test(cellText(ws, r, c))) continue;
        const k = id === 'rma' ? c + 5 : c + 1; const nb = ws.getCell(r, k);
        if (!isSlave(nb) && !cellText(ws, r, k) && k < t.sc + def.keys.length) nb.value = 'MOSY';
      }
    }
  }

  function writeKpiNotes(ws, id, recs, mode) {
    const LBL = [['charac', /^CHARACTERIZATION/i], ['issues', /^Issues/i], ['facilitating', /^Facilitating/i], ['highlights', /^Highlights/i]];
    for (let r = 1; r <= Math.min(ws.rowCount, 600); r++) {
      const maxR = Math.min(ws.rowCount, 600);
      const a = cellText(ws, r, 1); const hit = LBL.find(([, re]) => re.test(a)); if (!hit) continue;
      let hindC = 0, actC = 0; for (let c = 2; c <= 20; c++) { const v = cellText(ws, r, c); if (/^Hindering/i.test(v)) hindC = c; if (/^Actions/i.test(v)) actC = c; }
      // district style: following rows carry school names in column A
      const named = []; let k = r + 1;
      for (; k < r + 18 && k <= maxR; k++) { const v = cellText(ws, k, 1); if (!v || /^Note/i.test(v) || LBL.some(([, re]) => re.test(v))) break; if (P.ROSTER.some(s => P.sameSchool(v, s.name)) || recs.some(x => P.sameSchool(v, x.school))) named.push(k); else break; }
      const fieldsFor = rec => { const nt = (rec.notes && rec.notes[id]) || {}; return nt; };
      if (named.length && mode === 'district') {
        // the template lists one district's schools here: rewrite the list with THIS district's schools (rows added when needed)
        if (recs.length > named.length) { const add = recs.length - named.length; growRows(ws, named[named.length - 1] + 1, add, named[0]); for (let i = 1; i <= add; i++) named.push(named[named.length - 1] + 1); }
        named.forEach((row, i) => {
          const rec = recs[i];
          if (!rec) { setVal(ws, row, 1, null); if (hit[0] === 'issues') { if (hindC) setVal(ws, row, hindC, null); if (actC) setVal(ws, row, actC, null); } return; }
          const nt = fieldsFor(rec), main = hit[0] === 'issues' ? nt.issues : nt[hit[0]];
          setVal(ws, row, 1, rec.school + (main ? ' – ' + main : ''));
          if (hit[0] === 'issues') { if (hindC) setVal(ws, row, hindC, nt.hindering || null); if (actC) setVal(ws, row, actC, nt.actions || null); }
        });
        r = named[named.length - 1];
      } else if (recs.length === 1) {
        const nt = fieldsFor(recs[0]); const row = named.length ? named[0] : r + 1;
        named.forEach(x => setVal(ws, x, 1, null));
        if (hit[0] === 'issues') { setVal(ws, row, 1, nt.issues || null); if (hindC) setVal(ws, row, hindC, nt.hindering || null); if (actC) setVal(ws, row, actC, nt.actions || null); }
        else setVal(ws, row, 1, nt[hit[0]] || null);
      }
    }
  }

  function wsSection(ws, re, mapping) {
    const maxR = Math.min(ws.rowCount, 400); let title = -1;
    for (let r = 1; r <= maxR && title < 0; r++) for (let c = 1; c <= 3; c++) if (re.test(cellText(ws, r, c))) { title = r; break; }
    if (title < 0) return null;
    const cols = Object.values(mapping).map(colIdx);
    let start = title + 1;
    for (let k = 0; k < 3; k++) {
      const vals = cols.map(c => cellText(ws, start, c)).filter(Boolean);
      const rowAny = Array.from({ length: 12 }, (_, i) => cellText(ws, start, i + 1)).filter(Boolean);
      if (headerish(vals) || (!vals.length && rowAny.some(v => SEC_HEADER.test(v)))) start++; else break;
    }
    let end = start;
    while (end <= maxR) { const a = cellText(ws, end, 1); if (SECTION_END.test(a)) break; end++; }
    return { title, start, end: end - 1 };
  }

  function writeSection(ws, sid, re, mapping, rows) {
    const b = wsSection(ws, re, mapping); if (!b) return `Section "${P.SECTIONS[sid].title}" not found in "${ws.name}".`;
    for (let r = b.start; r <= b.end; r++) for (const L of Object.values(mapping)) setVal(ws, r, colIdx(L), null);
    const cap = b.end - b.start + 1;
    rows.slice(0, cap).forEach((row, i) => { for (const [f, L] of Object.entries(mapping)) { const v = row[f]; setVal(ws, b.start + i, colIdx(L), v === '' || v == null ? null : (typeof v === 'string' && v.trim() !== '' && !isNaN(+v) && P.SECTIONS[sid].cols.find(c => c[0] === f)?.[2] === 'n' ? +v : v)); } });
    if (rows.length > cap) {
      const last = b.start + cap - 1, firstKey = Object.keys(mapping)[0];
      const extra = rows.slice(cap - 1).map(r => Object.values(r).filter(Boolean).join(' – ')).join('\n');
      setVal(ws, last, colIdx(mapping[firstKey]), extra);
      return `"${P.SECTIONS[sid].title}": ${rows.length} rows but the template has ${cap}; the extra rows were combined into the last row.`;
    }
    return null;
  }

  function writeHeaderAndSignatories(wb, rec, mode, people, districtName) {
    wb.worksheets.forEach(ws => {
      const maxR = Math.min(ws.rowCount, 400);
      for (let r = 1; r <= maxR; r++) {
        for (let c = 1; c <= 8; c++) {
          if (isSlave(ws.getCell(r, c))) continue;
          const v = cellText(ws, r, c); if (!v) continue;
          if (/^Name of School:?$/i.test(v) && mode === 'school') setVal(ws, r, c + 1, rec.schoolFull.toUpperCase());
          if (/^District:?$/i.test(v)) {
            // value goes in the next empty-ish cell to the right
            const dists = P.ROSTER.map(x => x.district);
            for (let k = c + 1; k <= c + 2; k++) { if (isSlave(ws.getCell(r, k))) continue; const cur = cellText(ws, r, k); if (!cur || dists.includes(cur.toUpperCase())) { setVal(ws, r, k, districtName); break; } if (cur) break; }
          }
          if (/^School:\s*_+/i.test(v) && mode === 'school') setVal(ws, r, c, 'School: ' + rec.schoolFull.toUpperCase());
          if (/^District:\s*_+/i.test(v)) setVal(ws, r, c, 'District: ' + districtName);
        }
        const a = cellText(ws, r, 1);
        if (/^Prepared by/i.test(a) || /^Noted/i.test(a)) {
          const prep = /^Prepared/i.test(a);
          const name = prep ? people.head : people.psds, pos = prep ? people.headPos : people.psdsPos;
          if (!name) continue;
          for (let k = r + 1; k < r + 6; k++) {
            const t = cellText(ws, k, 1);
            if (/^(SH|PSDS\/PID\/HTID)$/i.test(t) || (t && k > r + 1)) { setVal(ws, k, 1, name.toUpperCase()); const pc = cellText(ws, k + 1, 2) ? 2 : (cellText(ws, k + 1, 1) ? 1 : 2); setVal(ws, k + 1, pc, pos || ''); break; }
          }
        }
      }
    });
  }

  /**
   * Fill the official template.
   * mode 'school': recs = [one record]. mode 'district': recs = all schools of the district.
   */
  async function buildWorkbook(templateBuf, recs, profileId, mode, meta) {
    const profile = P.PROFILES[profileId];
    const wb = new g.ExcelJS.Workbook();
    await wb.xlsx.load(templateBuf);
    const log = []; const district = (meta && meta.district) || (recs[0] && recs[0].district) || '';
    for (const id of Object.keys(P.KPIS)) {
      const def = P.KPIS[id]; const ws = wsFind(wb, def.sheet); if (!ws) continue;
      const m = writeKpiSheet(ws, def, id, recs, mode, district); if (m) log.push(m);
    }
    const ns = wsFind(wb, profile.narrativeSheet);
    if (ns) {
      for (const [sid, re, mapping] of profile.sections) {
        let rows;
        if (mode === 'school') rows = (recs[0].sections[sid] || []);
        else if (sid === 'summary') {
          rows = recs.map(r => { const s = r.sections.summary || []; const sum = k => s.reduce((a, b) => a + P.num(b[k]), 0); return { kra: r.school, outTarget: sum('outTarget'), outAcc: sum('outAcc'), actTarget: sum('actTarget'), actAcc: sum('actAcc'), finTarget: sum('finTarget'), finAcc: sum('finAcc') }; });
        } else rows = recs.flatMap(r => (r.sections[sid] || []).map(row => { const f = Object.keys(mapping)[0]; return Object.assign({}, row, { [f]: r.school + ': ' + (row[f] || '') }); }));
        const m = writeSection(ns, sid, re, mapping, rows); if (m) log.push(m);
      }
    }
    // Catch-up plan sheet
    const cs = profile.catchupSheet && wsFind(wb, profile.catchupSheet);
    if (cs) {
      let h = -1; for (let r = 1; r <= 40; r++) if (/^Output Indicators/i.test(cellText(cs, r, 1))) { h = r; break; }
      if (h > 0) {
        const rows = mode === 'school' ? (recs[0].sections.catchup || []) : recs.flatMap(r => (r.sections.catchup || []).map(x => Object.assign({}, x, { indicator: r.school + ': ' + (x.indicator || '') })));
        let end = h + 1; while (end < h + 30 && !/^Prepared/i.test(cellText(cs, end, 1))) end++;
        rows.slice(0, end - h - 1).forEach((x, i) => ['indicator', 'target', 'reason', 'action', 'incharge'].forEach((f, j) => setVal(cs, h + 1 + i, j + 1, x[f] || null)));
      }
    }
    const people = mode === 'school' ? recs[0].people : { head: (meta && meta.preparer) || '', headPos: (meta && meta.preparerPos) || 'Public Schools District Supervisor', psds: (meta && meta.noted) || '', psdsPos: (meta && meta.notedPos) || '' };
    writeHeaderAndSignatories(wb, recs[0] || {}, mode, people, district);
    wb.calcProperties = Object.assign(wb.calcProperties || {}, { fullCalcOnLoad: true });
    const out = await wb.xlsx.writeBuffer();
    return { buffer: out, log };
  }

  g.PIRPA = Object.assign(g.PIRPA, { importWorkbook, buildWorkbook, _dbg: { sectionBounds, findTitleRow, readSections } });
})(typeof window !== 'undefined' ? window : globalThis);
