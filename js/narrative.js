/* =====================================================================
   NARRATIVE & CAPTIONS — one generic text for all schools, filled with each
   school's own names, numbers, dates and places. Always editable.
   Division can change the wording in js/config.js → narrative.
   Tokens: {school} {schoolShort} {district} {address} {head} {headPos}
           {psds} {quarter} {year} {date} {venue} {participants} {mode}
           {teachers} {learners} {sy}
   ===================================================================== */
(function (g) {
  const P = g.PIRPA, n = P.num;
  const fmt = v => (+v || 0).toLocaleString('en-PH');
  const pct = (a, b) => b ? Math.round(100 * a / b) + '%' : '0%';
  const plural = (k, one, many) => k === 1 ? one : many;

  const DEFAULTS = {
    post: {
      intro: '{school} conducted its {quarter} School Program Implementation Review and Performance Assessment / Monitoring, Evaluation and Adjustment (PIRPA/MEA) on {date} at {venue} to review its performance indicators and the implementation of its programs, projects and activities (PPAs), to address issues and concerns, and to strengthen its best practices and innovations.',
      scope: 'The PIRPA/MEA covered the status of the performance indicators, the summary of accomplishments against the committed outputs in the AIP/WFP, the top three highlights, good practices and innovations, issues and concerns, and the insights gained for the {quarter} of CY {year}.',
      method: '{participants} participants, led by {head}, {headPos}, gathered {mode} at {venue}. The school presented its data and the group reviewed the performance indicators, discussed facilitating and hindering factors through a focus group discussion, and agreed on adjustments and next steps.',
      summary: 'The {quarter} PIRPA/MEA of {school} was productive. Issues and concerns were identified together with their facilitating and hindering factors and the actions to be taken. Best practices will be sustained to keep improving the performance of the school.',
      districtIntro: 'The District of {district} conducted its {quarter} District PIRPA/MEA on {date} at {venue} with {participants} participants from {schools} schools to consolidate and validate the schools\' performance indicators and accomplishments and to agree on the technical assistance needed.'
    },
    captions: [
      'The {quarter} School PIRPA/MEA of {school}, held on {date} at {venue}.',
      '{head}, {headPos}, presents the performance indicators of {schoolShort}.',
      'Teachers of {schoolShort} review the quarter\'s accomplishments and issues.',
      'Open forum and agreements during the {quarter} PIRPA/MEA.',
      'Technical assistance and feedback during the School PIRPA/MEA of {schoolShort}.',
      'The {participants} participants of the {quarter} PIRPA/MEA of {school}, District of {district}.'
    ]
  };
  const T = () => { const c = (g.PIRPA_CONFIG || {}).narrative || {}; return { post: Object.assign({}, DEFAULTS.post, c.post || {}), captions: (c.captions && c.captions.length) ? c.captions : DEFAULTS.captions }; };

  function longDate(s) { if (!s) return '___'; const d = new Date(s + 'T00:00:00'); return isNaN(d) ? s : d.toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric' }); }
  function tokens(rec, prof, extra) {
    const p = P.PROFILES[rec.quarter] || P.PROFILES[P.CURRENT];
    const sp = (prof || {});
    return Object.assign({
      school: rec.schoolFull, schoolShort: shortName(rec.school), district: titleCase(rec.district), address: sp.address || (rec.schoolFull + ', ' + titleCase(rec.district) + ', Aklan'),
      head: rec.people.head ? titleName(rec.people.head) : 'the School Head', headPos: rec.people.headPos || 'School Head', psds: rec.people.psds ? titleName(rec.people.psds) : 'the PSDS',
      quarter: p.ordinal + ' Quarter', year: p.year, sy: p.year + '–' + (p.year + 1), date: longDate(rec.conduct.date), venue: rec.conduct.venue || rec.schoolFull,
      participants: rec.conduct.participants || '___', mode: String(rec.conduct.mode || 'face-to-face').toLowerCase(),
      teachers: (sp.staff || []).filter(s => /teacher|master/i.test(s.pos || '')).length || '___'
    }, extra || {});
  }
  function titleCase(s) { return String(s || '').toLowerCase().replace(/(^|[\s.\-'(])([a-zñ])/g, (m, a, c) => a + c.toUpperCase()); }
  const shortName = s => titleCase(s).replace(/\b(Es|Is|Nhs|Nnsf|Nis|Cs)\b/g, m => m.toUpperCase());
  function titleName(s) { return /[a-z]/.test(s) ? s : titleCase(s).replace(/\b(Ii|Iii|Iv|Vi|Ceso)\b/g, m => m.toUpperCase()).replace(/\bPhd\b/g, 'PhD').replace(/\bEdd\b/g, 'EdD'); }
  function fill(tpl, tk) { return String(tpl).replace(/\{(\w+)\}/g, (m, k) => tk[k] != null && tk[k] !== '' ? tk[k] : m); }

  /* ---------- captions for photos ---------- */
  function captions(rec, prof, count) { const tk = tokens(rec, prof); const list = T().captions; return Array.from({ length: count }, (_, i) => fill(list[i % list.length], tk)); }

  /* ---------- KPI characterization and highlights drafted from the numbers ---------- */
  function draftKpi(id, rec, prev) {
    const q = P.PROFILES[rec.quarter], t = P.totals(rec), pt = prev ? P.totals(prev) : null, pq = prev ? P.PROFILES[prev.quarter].ordinal + ' Quarter' : '';
    const sch = rec.schoolFull, out = {};
    const cmp = (now, before, unit) => { if (before == null || !pt) return ''; if (now === before) return `, the same as in the ${pq}`; return `, ${now < before ? 'down' : 'up'} from ${fmt(before)} ${unit || ''} in the ${pq}`.replace(/\s+in/, ' in'); };
    switch (id) {
      case 'lrdo': { const a = t.lrdo; const parts = [['elementary', a.es.t], ['junior high', a.jhs.t], ['senior high', a.shs.t]].filter(x => x[1]).map(x => `${x[1]} in ${x[0]}`);
        out.charac = `${sch} has ${fmt(a.all.t)} ${plural(a.all.t, 'learner', 'learners')} at risk of dropping out this quarter${a.all.t ? ` (${a.all.m} male, ${a.all.f} female${parts.length > 1 ? '; ' + parts.join(', ') : ''})` : ''}${cmp(a.all.t, pt && pt.lrdo.all.t)}.`;
        if (!a.all.t) out.highlights = `Zero learners at risk of dropping out.`; break; }
      case 'bully': { const a = t.bully.all.t; out.charac = a ? `${fmt(a)} bullying and child abuse ${plural(a, 'case was', 'cases were')} acted upon this quarter.` : `No bullying or child abuse case was reported this quarter.`; break; }
      case 'crla': { const c = t.crla; if (!c.total) break;
        out.charac = `Of ${fmt(c.total)} CRLA results (${q.period}), ${fmt(c.rgl)} (${pct(c.rgl, c.total)}) are reading at grade level, ${fmt(c.tra)} transitioning, ${fmt(c.dev)} developing, ${fmt(c.he)} high emerging and ${fmt(c.le)} low emerging` + (pt && pt.crla.total ? `; reading at grade level was ${pct(pt.crla.rgl, pt.crla.total)} in the ${pq}.` : '.');
        out.highlights = `${pct(c.rgl + c.tra, c.total)} of learners are transitioning or reading at grade level.`; break; }
      case 'philEng': case 'philFil': { const lang = id === 'philEng' ? 'English' : 'Filipino'; const per = q.philPeriods[q.philPeriods.length - 1]; const x = t[id][per]; const b = t[id].bosy;
        if (!x.tested && !b.tested) break; const use = x.tested ? x : b, pl = x.tested ? per.toUpperCase() : 'BOSY';
        out.charac = `${fmt(use.tested)} of ${fmt(use.enrol)} learners took the Phil-IRI Group Screening Test in ${lang} (${pl}); ${fmt(use.gst)} (${pct(use.gst, use.tested)}) scored at or below the cut-off and will take the graded passages` + (per === 'mosy' && b.tested && x.tested ? `, compared with ${fmt(b.gst)} (${pct(b.gst, b.tested)}) at BOSY.` : '.'); break; }
      case 'rma': { const per = q.rmaPeriods.slice().reverse().find(p => t.rma[p].total) || 'p1'; const r = t.rma[per]; if (!r.total) break;
        out.charac = `${fmt(r.total)} learners were assessed in the RMA (${per === 'p1' ? 'BOSY' : 'MOSY'}): ${fmt(r.hp + r.p)} (${pct(r.hp + r.p, r.total)}) proficient or highly proficient, ${fmt(r.np)} nearly proficient, and ${fmt(r.lp + r.notp)} (${pct(r.lp + r.notp, r.total)}) low or not proficient.`; break; }
      case 'instSup': { const s = t.instSup; if (!s.target && !s.actual) break;
        out.charac = `The School Head conducted ${fmt(s.actual)} of ${fmt(s.target)} targeted instructional supervisions (${pct(s.actual, s.target)}).`;
        if (s.target && s.actual >= s.target) out.highlights = `${pct(s.actual, s.target)} of instructional supervision conducted.`; break; }
      case 'lac': case 'otherTr': { const x = t[id]; if (!x.t) break; out.charac = `${fmt(x.t)} ${plural(x.t, 'teacher', 'teachers')} (${x.m} male, ${x.f} female) attended ${id === 'lac' ? 'LAC sessions' : 'other trainings'} this quarter${cmp(x.t, pt && pt[id].t, '')}.`; break; }
      case 'trained': { const x = t.trained; const tot = x.teachers.t + x.sh.t + x.psds.t + x.nt.t; if (!tot) break;
        out.charac = `${fmt(tot)} personnel were trained this quarter, counted once: ${[['teachers', x.teachers.t], ['school head', x.sh.t], ['PSDS/PID', x.psds.t], ['non-teaching staff', x.nt.t]].filter(y => y[1]).map(y => `${y[1]} ${y[0]}`).join(', ')}.`; break; }
      case 'awards': { const a = t.awards; if (!a.total) break; const aw = rec.kpi.awards || {};
        const lv = P.AW_LV.map((l, i) => [P.AW_LV_NAME[i], P.AW_ROWS.reduce((s, r) => s + n(aw[r + '.' + l]), 0)]).filter(x => x[1]);
        out.charac = `${sch} received ${fmt(a.total)} ${plural(a.total, 'award', 'awards')} this quarter: ${P.AW_ROWS.filter(r => a[r]).map(r => `${a[r]} for ${P.AW_ROW_NAME[r].toLowerCase()}`).join(', ')}` + (lv.length ? ` (${lv.map(x => `${x[1]} ${x[0].toLowerCase()}`).join(', ')}).` : '.');
        out.highlights = `${fmt(a.total)} awards earned by learners and personnel.`; break; }
      case 'stake': { const s = t.stake; if (!s.count && !s.amount) break; out.charac = `${fmt(s.count)} ${plural(s.count, 'stakeholder', 'stakeholders')} took part in school activities, with donations worth ₱${(s.amount || 0).toLocaleString('en-PH', { minimumFractionDigits: 2 })}.`; break; }
      case 'mooe': { const m = rec.kpi.mooe || {}; if (m.liquidated === '' || m.liquidated == null) break; out.charac = n(m.liquidated) ? `The school's MOOE for the quarter was liquidated${m.remarks ? ' (' + m.remarks + ')' : ''}.` : `The school's MOOE for the quarter is not yet liquidated${m.remarks ? ' (' + m.remarks + ')' : ''}.`; if (n(m.liquidated)) out.highlights = '100% MOOE liquidated.'; break; }
    }
    return out;
  }

  /* fill only empty notes, never overwrite what the school typed */
  function fillEmptyNotes(rec, prev, ids) {
    let k = 0; (ids || P.PROFILES[rec.quarter].kpis).forEach(id => {
      const d = draftKpi(id, rec, prev); const o = rec.notes[id] = rec.notes[id] || {};
      Object.entries(d).forEach(([f, v]) => { if (v && !String(o[f] || '').trim()) { o[f] = v; k++; } });
    });
    return k;
  }

  function draftPost(rec, prof, extra) {
    const t = T().post, tk = tokens(rec, prof, extra);
    const pr = P.PROFILES[rec.quarter], TT = P.totals(rec);
    const top = (rec.sections.top3 || []).map(x => String(x.actual || x.target || '').trim()).filter(Boolean);
    const iss = (rec.sections.issues || []).map(x => String(x.output || x.operational || x.policy || '').trim()).concat((rec.sections.gaps || []).map(x => String(x.gap || '').trim())).filter(Boolean);
    const sm = rec.sections.summary || []; const s = k => sm.reduce((a, b) => a + n(b[k]), 0);
    const f = ['Good points:'];
    if (s('outTarget')) f.push(`• ${pct(s('outAcc'), s('outTarget'))} of committed outputs and ${pct(s('actAcc'), s('actTarget'))} of planned activities for the quarter were accomplished.`);
    if (s('finTarget')) f.push(`• ${pct(s('finAcc'), s('finTarget'))} of the financial target (₱${fmt(s('finAcc'))} of ₱${fmt(s('finTarget'))}) was utilized.`);
    if (TT.instSup.target) f.push(`• Instructional supervision: ${TT.instSup.actual} of ${TT.instSup.target} conducted.`);
    f.push(`• Learners at risk of dropping out: ${TT.lrdo.all.t}.`);
    top.forEach(x => f.push('• ' + x));
    if (iss.length) { f.push('Areas for enhancement:'); iss.forEach(x => f.push('• ' + x)); }
    const recs = (rec.sections.issues || []).map(x => String(x.action || '').trim()).concat((rec.sections.gaps || []).map(x => String(x.recommendation || '').trim())).concat((rec.sections.catchup || []).map(x => String(x.action || '').trim())).filter(Boolean);
    return {
      intro: fill(extra && extra.schools ? t.districtIntro : t.intro, tk), scope: fill(t.scope, tk), method: fill(t.method, tk), findings: f.join('\n'), summary: fill(t.summary, tk),
      recommendations: recs.length ? Array.from(new Set(recs)).map(x => '• ' + x).join('\n') : '• Close monitoring of the implementation of PPAs and of the actions to resolve the identified issues.\n• Implement the remaining PPAs as planned.'
    };
  }

  g.PIRPA = Object.assign(g.PIRPA, { NARR: { DEFAULTS, tokens, fill, captions, draftKpi, fillEmptyNotes, draftPost, titleName } });
})(typeof window !== 'undefined' ? window : globalThis);
