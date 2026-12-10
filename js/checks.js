/* =====================================================================
   DATA CHECKS — accuracy before anything is generated or submitted.
   error = must be fixed before submitting; warn = review (may be right).
   Many come with a one-click fix. Rules are plain functions: add more anytime.
   ===================================================================== */
(function (g) {
  const P = g.PIRPA, n = P.num;
  const QWORD = { 1: ['1st', 'first'], 2: ['2nd', 'second'], 3: ['3rd', 'third'], 4: ['4th', 'fourth'] };
  const QMONTHS = { 1: [1, 2, 3], 2: [4, 5, 6], 3: [7, 8, 9], 4: [10, 11, 12] };

  // every editable text in a record, with a setter so fixes can rewrite it
  function texts(rec) {
    const out = [];
    Object.entries(rec.notes || {}).forEach(([id, o]) => Object.keys(o || {}).forEach(f => typeof o[f] === 'string' && out.push({ where: 'kpi:' + id, label: (P.KPIS[id] || {}).title + ' – ' + f, get: () => o[f], set: v => { o[f] = v; } })));
    Object.entries(rec.sections || {}).forEach(([sid, list]) => (list || []).forEach((row, i) => Object.keys(row || {}).forEach(f => typeof row[f] === 'string' && out.push({ where: 'sec:' + sid, label: ((P.SECTIONS[sid] || {}).title || sid) + ' row ' + (i + 1), get: () => row[f], set: v => { row[f] = v; } }))));
    Object.keys(rec.post || {}).forEach(f => typeof rec.post[f] === 'string' && out.push({ where: 'post', label: 'Post-PIRPA ' + f, get: () => rec.post[f], set: v => { rec.post[f] = v; } }));
    (rec.captions || []).forEach((c, i) => typeof c === 'string' && out.push({ where: 'photos', label: 'Photo caption ' + (i + 1), get: () => rec.captions[i], set: v => { rec.captions[i] = v; } }));
    ['venue'].forEach(f => out.push({ where: 'start', label: 'Venue', get: () => rec.conduct[f] || '', set: v => { rec.conduct[f] = v; } }));
    return out;
  }
  const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // another school's name as written in a report: its own place name + its own school type (or that type's short form)
  const TYPE_ABBR = { 'elementary school': 'ES|E\\.S\\.', 'integrated school': 'IS', 'national high school': 'NHS', 'national school of fisheries': 'NSF' };
  function schoolNamePatterns(s) {
    const m = String(s.full || '').match(/^(.*?)\s+(Elementary School|Integrated School|National School of Fisheries|National High School)\b/i);
    let base, type;
    if (m) { base = m[1].trim(); type = m[2]; }
    else { const k = String(s.name || '').match(/^(.*?)\s+(ES|IS|NHS)$/i); base = k ? k[1] : String(s.name || ''); type = k ? { ES: 'Elementary School', IS: 'Integrated School', NHS: 'National High School' }[k[2].toUpperCase()] : 'School'; }
    const words = base.split(/\s+/).filter(Boolean).map(w => esc(w).replace(/Camanci|Camansi/i, 'Camans?ci'));
    const abbr = TYPE_ABBR[type.toLowerCase()];
    return new RegExp('\\b' + words.join('\\s+') + '\\s+(' + esc(type).replace(/\s+/g, '\\s+') + (abbr ? '|' + abbr : '') + ')(?![A-Za-z])', 'gi');
  }

  function run(rec, opt) {
    opt = opt || {}; const prof = P.PROFILES[rec.quarter], out = [];
    const add = (level, where, msg, fix) => out.push({ level, where, msg, fix });
    const kp = rec.kpi || {}, grades = P.gradesFor(rec.levels);
    const staff = (opt.profile && opt.profile.staff) || [];
    const teachers = staff.filter(s => /teacher|master|sped|kinder/i.test(s.pos || '')).length;

    /* 1. data in grades the school does not offer */
    ['lrdo', 'bully', 'philEng', 'philFil', 'rma'].forEach(id => {
      const o = kp[id] || {}; const bad = Object.keys(o).filter(k => { const gr = k.split('.')[0]; return /^(K|G\d+)$/.test(gr) && !grades.includes(gr) && n(o[k]); });
      if (bad.length) add('error', 'kpi:' + id, `${P.KPIS[id].title}: has numbers for grades this school does not offer (${Array.from(new Set(bad.map(k => P.GR_NAME[k.split('.')[0]]))).join(', ')}).`, { label: 'Remove those numbers', apply: r => bad.forEach(k => delete r.kpi[id][k]) });
    });
    /* 2. Phil-IRI: tested ≤ enrolment, at/below cut-off ≤ tested */
    ['philEng', 'philFil'].forEach(id => {
      const o = kp[id] || {}; const same = [];
      P.PHIL_GR.forEach(gr => ['bosy', 'mosy'].forEach(p => {
        const e = n(o[`${gr}.enrol_${p}`]), t = n(o[`${gr}.tested_${p}`]), s = n(o[`${gr}.gst_${p}`]);
        if (e && t > e) add('error', 'kpi:' + id, `${P.KPIS[id].title}, ${P.GR_NAME[gr]} ${p.toUpperCase()}: ${t} tested but only ${e} enrolled.`);
        if (s > t && t) add('error', 'kpi:' + id, `${P.KPIS[id].title}, ${P.GR_NAME[gr]} ${p.toUpperCase()}: ${s} at/below the cut-off but only ${t} tested.`);
        if (s && !t) add('error', 'kpi:' + id, `${P.KPIS[id].title}, ${P.GR_NAME[gr]} ${p.toUpperCase()}: ${s} at/below the cut-off but no learners tested.`, { label: `Set tested = ${s}`, apply: r => { r.kpi[id][`${gr}.tested_${p}`] = s; } });
        if (s && t && s === t && e && s === e) same.push(P.GR_NAME[gr] + (p === 'mosy' ? ' MOSY' : ''));
      }));
      if (same.length) add('warn', 'kpi:' + id, `${P.KPIS[id].title}: enrolment, number tested and at/below cut-off are the same number for ${same.join(', ')}. Did every learner score at or below the cut-off, or was the number tested entered in the cut-off column?`);
    });
    /* 3. CRLA: a grade group left empty while others have data */
    { const c = kp.crla || {}; const sums = P.CRLA_GRP.map(gp => [gp, P.CRLA_LV.reduce((a, l) => a + n(c[gp + '.' + l]), 0)]); if (sums.some(x => x[1]) && grades.includes('G1')) sums.filter(x => !x[1]).forEach(([gp]) => add('warn', 'kpi:crla', `CRLA: ${P.CRLA_GRP_NAME[gp]} has no data.`)); }
    /* 4. supervision, LAC, trainings vs. staff */
    { const s = kp.instSup || {}; if (n(s.actual) > n(s.target) && n(s.target)) add('warn', 'kpi:instSup', `Instructional supervision: ${s.actual} conducted is more than the target of ${s.target}. Explain under "Reasons for Under/Over-achievement".`);
      if (n(s.actual) && !n(s.target)) add('error', 'kpi:instSup', 'Instructional supervision: actual is filled but the target is blank or 0.'); }
    ['lac', 'otherTr'].forEach(id => { const o = kp[id] || {}; const t = n(o.m) + n(o.f); if (teachers && t > teachers) add('error', 'kpi:' + id, `${P.KPIS[id].title}: ${t} teachers, but the school profile lists only ${teachers} teachers.`); });
    { const tr = kp.trained || {}; const tt = n(tr['teachers.m']) + n(tr['teachers.f']); const lac = n((kp.lac || {}).m) + n((kp.lac || {}).f), oth = n((kp.otherTr || {}).m) + n((kp.otherTr || {}).f);
      if (teachers && tt > teachers) add('error', 'kpi:trained', `Teachers trained (counted once) is ${tt}, but the school profile lists ${teachers} teachers.`);
      if (tt > lac + oth && (lac || oth)) add('warn', 'kpi:trained', `Teachers trained (${tt}) is more than LAC (${lac}) plus other trainings (${oth}) combined.`);
      if (n(tr['sh.m']) + n(tr['sh.f']) > 1) add('error', 'kpi:trained', 'More than one School Head counted as trained.', { label: 'Set to 1', apply: r => { const m = n(r.kpi.trained['sh.m']) ? 1 : 0; r.kpi.trained['sh.m'] = m; r.kpi.trained['sh.f'] = m ? 0 : 1; } });
      if (n(tr['psds.m']) + n(tr['psds.f']) && opt.mode !== 'district') add('warn', 'kpi:trained', 'PSDS/PID trained is filled at school level; this is usually reported by the district only.'); }
    /* 5. stakeholders, MOOE */
    { const s = kp.stake || {}; if (n(s.amount) && !n(s.count)) add('error', 'kpi:stake', `Stakeholders: ₱${n(s.amount).toLocaleString()} in donations but 0 stakeholders.`); }
    { const m = kp.mooe || {}; if (m.liquidated !== '' && m.liquidated != null && ![0, 1].includes(n(m.liquidated))) add('error', 'kpi:mooe', 'MOOE liquidated must be 1 (yes) or 0 (no).'); }
    /* 6. summary of accomplishments */
    // over-achievement needs a reason, not a reminder per cell: one reminder, gone once a reason is written
    const explained = (rec.sections.underOver || []).some(u => ['physical', 'reason'].some(k => String(u[k] || '').trim().length > 10 && !/not yet determined|update once|none this quarter/i.test(u[k])));
    const over = [];
    (rec.sections.summary || []).forEach((r, i) => {
      [['outTarget', 'outAcc', 'outputs'], ['actTarget', 'actAcc', 'activities'], ['finTarget', 'finAcc', 'financial']].forEach(([a, b, l]) => {
        if (n(r[b]) && !n(r[a])) add('error', 'sec:summary', `Summary row ${i + 1} (${r.kra || 'no KRA'}): ${l} accomplished but no target.`);
        else if (n(r[b]) > n(r[a]) && n(r[a])) over.push(`${r.kra || 'row ' + (i + 1)} (${l} ${r[b]} vs target ${r[a]})`);
      });
      if ((n(r.outTarget) || n(r.actTarget)) && !String(r.kra || '').trim()) add('error', 'sec:summary', `Summary row ${i + 1}: KRA / Program is blank.`);
    });
    if (over.length && !explained) add('warn', 'sec:underOver', `Accomplished is more than the target in ${over.length === 1 ? over[0] : over.length + ' places: ' + over.join('; ')}. Explain it under "Reasons for Under/Over-achievement".`);
    if ((rec.sections.top3 || []).filter(x => x.target || x.actual).length > 3) add('error', 'sec:top3', 'Top Three Highlights has more than three rows.', { label: 'Keep the first three', apply: r => { r.sections.top3 = r.sections.top3.slice(0, 3); } });

    /* 7. copy-paste: other schools' names, wrong quarter words, wrong year */
    // skip any school whose name pattern would also match this school's own name
    const others = (opt.roster || P.ROSTER).filter(s => s.id !== rec.schoolId && !schoolNamePatterns(s).test(rec.schoolFull || '') && !schoolNamePatterns(s).test(rec.school || ''));
    const myQ = prof.q, wrongQ = Object.keys(QWORD).filter(k => +k !== myQ).flatMap(k => QWORD[k].map(w => [w, k]));
    texts(rec).forEach(t => {
      const v = t.get() || ''; if (!v.trim()) return;
      others.forEach(o => { const re = schoolNamePatterns(o); if (re.test(v)) add('warn', t.where, `${t.label} mentions ${o.full}. Copied from another school's report?`, { label: `Replace with ${rec.schoolFull}`, apply: () => t.set(t.get().replace(schoolNamePatterns(o), rec.schoolFull)) }); });
      wrongQ.forEach(([w, k]) => { const re = new RegExp('\\b' + w + '\\s+quarter\\b|\\bquarter\\s+' + k + '\\b|\\bQ' + k + '\\b', 'gi');
        // a comparison with an earlier quarter ("from 3 in the 3rd Quarter", "vs Q3") is correct, not a copy
        // not a copy: a future schedule ("1st quarter 2027") or a report that belongs to that quarter ("3rd Quarter Liquidation Report")
        const okAfter = m => { const a = v.slice(m.index + m[0].length, m.index + m[0].length + 30); const y = a.match(/^\s*(?:of\s+)?(?:CY\s*|FY\s*)?(20\d\d)/i); return (y && +y[1] > prof.year) || /^\s*(?:MOOE\s+)?(?:liquidation|report|MOVs?|accomplishment report)\b/i.test(a); };
        const real = (v.match(re) || []).length && Array.from(v.matchAll(new RegExp(re.source, 'gi'))).some(m => !okAfter(m) && (+k > myQ || !/(in|from|than|vs\.?|versus|compared with|compared to|since|during|last|previous)\s*(the\s+)?$/i.test(v.slice(Math.max(0, m.index - 28), m.index))));
        if (real) add('warn', t.where, `${t.label} says "${v.match(re)[0]}" but this is the ${prof.ordinal} Quarter.`, { label: `Change to ${prof.ordinal} Quarter`, apply: () => t.set(t.get().replace(new RegExp('\\b' + w + '\\s+quarter\\b', 'gi'), prof.ordinal + ' Quarter').replace(new RegExp('\\bquarter\\s+' + k + '\\b', 'gi'), 'Quarter ' + myQ).replace(new RegExp('\\bQ' + k + '\\b', 'g'), 'Q' + myQ)) }); });
      // a year in a historical fact ("built in 2006", "since 2015") is not stale text
      const yrs = Array.from(v.matchAll(/\b20\d\d\b/g)).filter(m => (+m[0] < prof.year - 1 || +m[0] > prof.year + 1) && !/(built|constructed|established|founded|opened|erected|renovated|repaired|donated|since|way back|dating back to)\s+(?:in\s+|on\s+|last\s+)?(?:[A-Za-z]+\s+)?$/i.test(v.slice(Math.max(0, m.index - 40), m.index))).map(m => m[0]);
      if (yrs.length && !/SY|school year|20\d\d\s*[-–]\s*20\d\d/i.test(v)) add('warn', t.where, `${t.label} mentions ${Array.from(new Set(yrs)).join(', ')}. Still correct for CY ${prof.year}?`);
    });
    /* 8. dates and conduct */
    if (rec.conduct.date) { const d = new Date(rec.conduct.date + 'T00:00:00'); if (d.getFullYear() !== prof.year || !QMONTHS[myQ].includes(d.getMonth() + 1)) add('warn', 'start', `School PIRPA date (${rec.conduct.date}) is outside the ${prof.label}.`); }
    if (n(rec.conduct.participants) && staff.length && n(rec.conduct.participants) > staff.length + 15) add('warn', 'start', `${rec.conduct.participants} participants is much more than the ${staff.length} personnel in the school profile. Includes parents/stakeholders?`);
    /* 9. numbers identical to last quarter (often a sign of a copied file) */
    if (opt.prev) {
      const same = ['instSup', 'lac', 'otherTr', 'trained', 'awards', 'stake'].filter(id => { const a = kp[id] || {}, b = (opt.prev.kpi || {})[id] || {}; const ks = Object.keys(a).filter(k => !P.TEXT_KEYS[k]); return ks.length && ks.some(k => n(a[k])) && ks.every(k => n(a[k]) === n(b[k])); });
      if (same.length) add('warn', 'kpi', `Same numbers as the ${P.PROFILES[opt.prev.quarter].ordinal} Quarter: ${same.map(id => P.KPIS[id].title).join(', ')}. Updated for this quarter?`);
      const sameText = Object.entries(rec.notes || {}).filter(([id, o]) => o.charac && ((opt.prev.notes || {})[id] || {}).charac === o.charac).map(([id]) => P.KPIS[id] && P.KPIS[id].title).filter(Boolean);
      if (sameText.length) add('warn', 'kpi', `Characterization copied word for word from last quarter: ${sameText.join(', ')}.`, { label: 'Redraft them from this quarter\'s numbers', apply: r => sameText.forEach(t => { const id = Object.keys(P.KPIS).find(k => P.KPIS[k].title === t); r.notes[id].charac = ''; P.NARR.fillEmptyNotes(r, opt.prev, [id]); }) });
    }
    /* 10. signatories */
    if (rec.people.head && rec.people.psds && P.norm(rec.people.head) === P.norm(rec.people.psds)) add('error', 'start', 'School Head and PSDS have the same name.');
    const seen = new Set(); return out.filter(x => !seen.has(x.msg) && seen.add(x.msg));
  }

  g.PIRPA = Object.assign(g.PIRPA, { runChecks: run });
})(typeof window !== 'undefined' ? window : globalThis);
