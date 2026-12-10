/* =====================================================================
   GENERATORS — PIRPA/MEA presentation (PptxGenJS) and Word documents
   (docx): M&E Tool, Validation Checklist, Post-PIRPA Report.
   Same functions serve school (1 record) and district (many records).
   ===================================================================== */
(function (g) {
  const P = g.PIRPA, n = P.num;
  const BLUE = '1F3C88', RED = 'C8102E', GOLD = 'F2B705', INK = '222222', MUTED = '5B6478', HEAD = '1F4E9A', ZEBRA = 'EEF2FA';
  const FONT = 'Arial';
  const fmt = v => (+v || 0).toLocaleString('en-PH');
  const peso = v => '₱' + (+v || 0).toLocaleString('en-PH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const pct = (a, b) => b ? Math.round(100 * a / b) + '%' : '—';
  const clean = s => String(s == null ? '' : s).trim();

  /* ---------- merged view: one record for the school, or a district roll-up ---------- */
  function rollup(recs) {
    if (recs.length === 1) return recs[0];
    const out = { kpi: {}, notes: {}, sections: {} };
    for (const id of Object.keys(P.KPIS)) {
      const o = {}; recs.forEach(r => Object.entries((r.kpi || {})[id] || {}).forEach(([k, v]) => { if (P.TEXT_KEYS[k]) return; o[k] = n(o[k]) + n(v); }));
      out.kpi[id] = o;
    }
    out.kpi.mooe = { liquidated: recs.filter(r => n(((r.kpi || {}).mooe || {}).liquidated)).length };
    return out;
  }

  /* ======================================================= PRESENTATION */
  async function buildDeck(recs, profileId, opts) {
    opts = opts || {};
    const prof = P.PROFILES[profileId], prev = opts.prevRecs || null;
    const district = recs.length > 1 || opts.mode === 'district';
    const R = rollup(recs), T = P.totals(R, profileId);
    const PT = prev && prev.length ? P.totals(rollup(prev), prof.compareWith) : null;
    const who = district ? ('DISTRICT OF ' + (opts.district || recs[0].district)) : recs[0].schoolFull.toUpperCase();
    const pptx = new g.PptxGenJS();
    pptx.layout = 'LAYOUT_16x9'; pptx.author = opts.presenter || ''; pptx.company = 'DepEd SDO Aklan';
    pptx.title = `${prof.ordinal} Quarter PIRPA/MEA – ${who}`;
    const BG = opts.assets || {};
    const tableOpts = { fontFace: FONT, fontSize: 9, color: INK, border: { type: 'solid', pt: 0.5, color: 'B8C2D6' }, valign: 'middle', autoPage: true, autoPageRepeatHeader: true, autoPageLineWeight: 0.1, newSlideStartY: 0.75 };
    const th = t => ({ text: String(t), options: { bold: true, color: 'FFFFFF', fill: { color: HEAD }, align: 'center', fontSize: 9 } });
    const td = (t, o) => ({ text: t == null ? '' : String(t), options: Object.assign({ fontSize: 9 }, o || {}) });
    const numCell = v => td(fmt(v), { align: 'right' });

    const contentSlide = (title, tag) => {
      const s = pptx.addSlide(); if (BG.content) s.background = { data: BG.content };
      s.addText(title, { x: 0.35, y: 0.18, w: 7.6, h: 0.5, fontFace: FONT, fontSize: 20, bold: true, color: BLUE });
      if (tag) s.addText(tag, { x: 8.0, y: 0.24, w: 1.7, h: 0.32, fontFace: FONT, fontSize: 9, bold: true, color: 'FFFFFF', fill: { color: RED }, align: 'center', shape: pptx.ShapeType.roundRect, rectRadius: 0.08 });
      return s;
    };
    const sectionSlide = (label, sub) => {
      const s = pptx.addSlide(); if (BG.section) s.background = { data: BG.section };
      s.addText(label, { x: 0.8, y: 1.9, w: 8.4, h: 1.3, fontFace: FONT, fontSize: 34, bold: true, color: BLUE, align: 'center', valign: 'middle' });
      if (sub) s.addText(sub, { x: 0.8, y: 3.15, w: 8.4, h: 0.4, fontFace: FONT, fontSize: 13, italic: true, color: MUTED, align: 'center' });
      return s;
    };
    const noteBox = (s, notes, y, h) => {
      const parts = [];
      const add = (label, t) => { if (clean(t)) { parts.push({ text: label + ': ', options: { bold: true, color: BLUE } }); parts.push({ text: clean(t) + '\n', options: { color: INK } }); } };
      add('Characterization', notes.charac); add('Issues (gaps)', notes.issues); add('Hindering factors', notes.hindering); add('Actions to be taken', notes.actions); add('Facilitating factors / best practices', notes.facilitating); add('Highlights', notes.highlights);
      if (!parts.length) return;
      s.addText(parts, { x: 0.35, y, w: 9.3, h, fontFace: FONT, fontSize: 9.5, valign: 'top', fill: { color: 'F7F9FD' }, line: { color: 'D5DCEA', pt: 0.5 }, margin: 6, fit: 'shrink' });
    };
    const notesOf = (id) => {
      if (!district) return (recs[0].notes || {})[id] || {};
      const join = f => recs.map(r => ((r.notes || {})[id] || {})[f] ? r.school + ' – ' + r.notes[id][f] : '').filter(Boolean).join('; ');
      return { charac: join('charac'), issues: join('issues'), hindering: join('hindering'), actions: join('actions'), facilitating: join('facilitating'), highlights: join('highlights') };
    };
    const delta = (now, before, lowerIsBetter) => {
      if (before == null) return '';
      const d = now - before; if (!d) return `No change from ${prof.compareWith ? P.PROFILES[prof.compareWith].ordinal + ' Qtr' : 'last quarter'} (${fmt(before)})`;
      const good = lowerIsBetter ? d < 0 : d > 0;
      return `${d > 0 ? '▲' : '▼'} ${fmt(Math.abs(d))} vs ${P.PROFILES[prof.compareWith].ordinal} Qtr (${fmt(before)}) – ${good ? 'improved' : 'needs attention'}`;
    };
    const bySchoolRows = (fn) => recs.map(r => [td(r.school, { bold: true })].concat(fn(P.totals(r, profileId), r)));

    /* 1. Title (logos occupy the upper 70% of the official background) */
    const logo = opts.logo || null;
    { const s = pptx.addSlide(); if (BG.title) s.background = { data: BG.title };
      if (logo) s.addImage({ data: logo, x: 0.3, y: 0.25, w: 0.95, h: 0.95, sizing: { type: 'contain', w: 0.95, h: 0.95 } });
      s.addText(who, { x: 0.4, y: 4.02, w: 9.2, h: 0.36, fontFace: FONT, fontSize: 19, bold: true, color: BLUE, align: 'center', fit: 'shrink' });
      s.addText(`${prof.ordinal.toUpperCase()} QUARTER PIRPA/MEA · CY ${prof.year}`, { x: 0.4, y: 4.38, w: 9.2, h: 0.3, fontFace: FONT, fontSize: 14, bold: true, color: RED, align: 'center' });
      const pres = district ? (opts.presenter || '') : [recs[0].people.head, recs[0].people.headPos].filter(Boolean).join(', ');
      s.addText((pres ? 'Presented by ' + pres + '  ·  ' : '') + (district ? 'Schools Division of Aklan' : 'District of ' + recs[0].district + ' · Schools Division of Aklan'), { x: 0.4, y: 4.68, w: 9.2, h: 0.28, fontFace: FONT, fontSize: 9.5, color: INK, align: 'center', fit: 'shrink' }); }

    /* 2. KPIs */
    sectionSlide('Analysis of KPIs', `Status of Performance Indicators · ${prof.label}`);
    for (const id of prof.kpis) {
      const def = P.KPIS[id];
      let s;
      if (id === 'lrdo' || id === 'bully') {
        const t = T[id], lv = [['Elementary (K–G6)', t.es], ['JHS (G7–10)', t.jhs], ['SHS (G11–12)', t.shs]];
        s = contentSlide(def.title, def.pillar);
        if (!district) {
          const rows = [[th('Level'), th('Male'), th('Female'), th('Total')]].concat(lv.map(([l, v]) => [td(l), numCell(v.m), numCell(v.f), numCell(v.t)])).concat([[td('Total', { bold: true }), numCell(t.all.m), numCell(t.all.f), td(fmt(t.all.t), { bold: true, align: 'right' })]]);
          s.addTable(rows, Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 5.2, colW: [2.2, 1, 1, 1] }));
        } else {
          const rows = [[th('School'), th('Elem'), th('JHS'), th('SHS'), th('Total')]].concat(bySchoolRows(x => [numCell(x[id].es.t), numCell(x[id].jhs.t), numCell(x[id].shs.t), numCell(x[id].all.t)])).concat([[td('DISTRICT', { bold: true }), numCell(t.es.t), numCell(t.jhs.t), numCell(t.shs.t), td(fmt(t.all.t), { bold: true, align: 'right' })]]);
          s.addTable(rows, Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 5.2, colW: [2.0, 0.8, 0.8, 0.8, 0.8], fontSize: 8 }));
        }
        s.addText([{ text: fmt(t.all.t) + '\n', options: { fontSize: 40, bold: true, color: t.all.t ? RED : '2E7D32' } }, { text: id === 'lrdo' ? 'learners at risk of dropping out' : 'cases acted upon', options: { fontSize: 11, color: MUTED } }],
          { x: 5.9, y: 0.85, w: 3.7, h: 1.3, align: 'center', fontFace: FONT });
        if (PT) s.addText(id === 'lrdo' ? delta(t.all.t, PT[id] ? PT[id].all.t : null, true) : `${P.PROFILES[prof.compareWith].ordinal} Qtr: ${fmt(PT[id] ? PT[id].all.t : 0)}`, { x: 5.9, y: 2.15, w: 3.7, h: 0.4, fontFace: FONT, fontSize: 9.5, color: BLUE, align: 'center' });
        if (district) { const withC = recs.filter(r => P.totals(r, profileId)[id].all.t > 0).length; s.addText(`${recs.length - withC} of ${recs.length} schools reported zero`, { x: 5.9, y: 2.55, w: 3.7, h: 0.35, fontFace: FONT, fontSize: 10, bold: true, color: INK, align: 'center' }); }
        noteBox(s, notesOf(id), 3.0, 1.55);
      } else if (id === 'crla') {
        s = contentSlide(`CRLA Results – ${prof.period} SY ${prof.year}–${prof.year + 1}`, def.pillar);
        const c = R.kpi.crla || {};
        const data = P.CRLA_LV.map((l, i) => ({ name: P.CRLA_LV_NAME[i], labels: P.CRLA_GRP.map(gp => P.CRLA_GRP_NAME[gp]), values: P.CRLA_GRP.map(gp => n(c[gp + '.' + l])) }));
        s.addChart(pptx.ChartType.bar, data, { x: 0.3, y: 0.75, w: 6.0, h: 2.3, barDir: 'bar', barGrouping: 'percentStacked', chartColors: ['C62828', 'EF6C00', 'F9A825', '7CB342', '2E7D32'], showLegend: true, legendPos: 'b', legendFontSize: 8, catAxisLabelFontSize: 9, valAxisLabelFontSize: 8, dataLabelFontSize: 8, showValue: true, dataLabelColor: 'FFFFFF' });
        const rows = [[th('Level'), th('Learners')]].concat(P.CRLA_LV.map((l, i) => [td(P.CRLA_LV_NAME[i]), numCell(T.crla[l])])).concat([[td('Total', { bold: true }), td(fmt(T.crla.total), { bold: true, align: 'right' })]]);
        s.addTable(rows, Object.assign({}, tableOpts, { x: 6.5, y: 0.8, w: 3.2, colW: [2.2, 1.0] }));
        if (PT && PT.crla.total) s.addText(`Reading at grade level: ${pct(T.crla.rgl, T.crla.total)} now vs ${pct(PT.crla.rgl, PT.crla.total)} in ${P.PROFILES[prof.compareWith].ordinal} Qtr`, { x: 6.5, y: 2.75, w: 3.2, h: 0.35, fontFace: FONT, fontSize: 9, color: BLUE });
        noteBox(s, notesOf(id), 3.15, 1.4);
      } else if (id === 'philEng' || id === 'philFil') {
        const o = R.kpi[id] || {};
        const grades = P.PHIL_GR.filter(gr => P.PHIL_GR.length && ['enrol_bosy', 'enrol_mosy', 'tested_bosy', 'gst_bosy', 'gst_mosy'].some(c => n(o[gr + '.' + c])));
        if (!grades.length && prof.kpis.indexOf(id) > -1 && !district) { /* still show an empty slide so the presenter sees the gap */ }
        s = contentSlide(def.title.replace('GST', 'Group Screening Test'), def.pillar);
        const per = prof.philPeriods;
        const head = [th('Grade')].concat(per.flatMap(p => [th('Tested ' + p.toUpperCase()), th('GST ≤ cut-off ' + p.toUpperCase())]));
        const rows = [head].concat((grades.length ? grades : ['G4', 'G5', 'G6']).map(gr => [td(P.GR_NAME[gr])].concat(per.flatMap(p => [numCell(o[gr + '.tested_' + p]), numCell(o[gr + '.gst_' + p])]))));
        s.addTable(rows, Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 5.4 }));
        const gs = grades.length ? grades : ['G4', 'G5', 'G6'];
        s.addChart(pptx.ChartType.bar, per.map(p => ({ name: p.toUpperCase() + ' (≤ cut-off)', labels: gs.map(gr => P.GR_NAME[gr]), values: gs.map(gr => n(o[gr + '.gst_' + p])) })), { x: 5.95, y: 0.75, w: 3.75, h: 2.3, barGrouping: 'clustered', chartColors: ['1F4E9A', 'F2B705'], showLegend: true, legendPos: 'b', legendFontSize: 8, showValue: true, dataLabelFontSize: 8, catAxisLabelFontSize: 8, valAxisHidden: true });
        noteBox(s, notesOf(id), 3.15, 1.4);
      } else if (id === 'rma') {
        const o = R.kpi.rma || {};
        s = contentSlide('RMA Numeracy Results' + (prof.rmaNotKpi ? ' (reference only)' : ''), def.pillar);
        const per = prof.rmaPeriods; const label = p => p === 'p1' ? 'BOSY' : 'MOSY';
        const gs = P.RMA_GR.filter(gr => per.some(p => P.RMA_LV.some(l => n(o[gr + '.' + p + '.' + l]))));
        const grades = gs.length ? gs : ['G1', 'G2', 'G3', 'G4', 'G5', 'G6'];
        const p0 = per.slice().reverse().find(p => grades.some(gr => P.RMA_LV.some(l => n(o[gr + '.' + p + '.' + l])))) || per[per.length - 1];
        s.addText('Chart: ' + label(p0), { x: 0.35, y: 3.0, w: 2, h: 0.2, fontFace: FONT, fontSize: 8, color: MUTED });
        const data = P.RMA_LV.map((l, i) => ({ name: P.RMA_LV_NAME[i], labels: grades.map(gr => P.GR_NAME[gr]), values: grades.map(gr => n(o[gr + '.' + p0 + '.' + l])) }));
        s.addChart(pptx.ChartType.bar, data, { x: 0.3, y: 0.75, w: 6.0, h: 2.35, barDir: 'bar', barGrouping: 'percentStacked', chartColors: ['2E7D32', '7CB342', 'F9A825', 'EF6C00', 'C62828'], showLegend: true, legendPos: 'b', legendFontSize: 8, catAxisLabelFontSize: 8, valAxisLabelFontSize: 8, showValue: true, dataLabelFontSize: 7, dataLabelColor: 'FFFFFF' });
        const rows = [[th('Level')].concat(per.map(p => th(label(p))))].concat(P.RMA_LV.map((l, i) => [td(P.RMA_LV_NAME[i])].concat(per.map(p => numCell(T.rma[p][l]))))).concat([[td('Total', { bold: true })].concat(per.map(p => td(fmt(T.rma[p].total), { bold: true, align: 'right' })))]);
        s.addTable(rows, Object.assign({}, tableOpts, { x: 6.5, y: 0.8, w: 3.2 }));
        if (prof.rmaNotKpi) s.addText('Note: RMA is not a KPI this quarter (per the division template).', { x: 6.5, y: 2.75, w: 3.2, h: 0.35, fontFace: FONT, fontSize: 8.5, italic: true, color: MUTED });
        noteBox(s, notesOf(id), 3.2, 1.35);
      } else if (id === 'instSup' || id === 'lac' || id === 'otherTr' || id === 'trained') {
        if (id !== 'instSup') continue; // these four share one slide, drawn at instSup
        s = contentSlide('Instructional Supervision, LAC & Trainings', 'QUALITY');
        const is = T.instSup;
        s.addText([{ text: `${fmt(is.actual)}/${fmt(is.target)}\n`, options: { fontSize: 34, bold: true, color: is.actual >= is.target && is.target ? '2E7D32' : RED } }, { text: `instructional supervision conducted (${pct(is.actual, is.target)})`, options: { fontSize: 10, color: MUTED } }], { x: 0.35, y: 0.8, w: 3.0, h: 1.4, align: 'center', fontFace: FONT });
        const rows = [[th('Indicator'), th('Male'), th('Female'), th('Total')],
          [td('Attended LAC sessions'), numCell(T.lac.m), numCell(T.lac.f), numCell(T.lac.t)],
          [td('Attended other trainings'), numCell(T.otherTr.m), numCell(T.otherTr.f), numCell(T.otherTr.t)],
          [td('Trained (counted once): Teachers'), numCell(T.trained.teachers.m), numCell(T.trained.teachers.f), numCell(T.trained.teachers.t)],
          [td('School Head'), numCell(T.trained.sh.m), numCell(T.trained.sh.f), numCell(T.trained.sh.t)],
          [td('PSDS/PID'), numCell(T.trained.psds.m), numCell(T.trained.psds.f), numCell(T.trained.psds.t)],
          [td('Non-teaching staff'), numCell(T.trained.nt.m), numCell(T.trained.nt.f), numCell(T.trained.nt.t)]];
        s.addTable(rows, Object.assign({}, tableOpts, { x: 3.55, y: 0.8, w: 6.1, colW: [3.1, 1, 1, 1] }));
        const nn = ['instSup', 'lac', 'otherTr', 'trained'].map(notesOf);
        const mergeN = f => nn.map(x => x[f]).filter(Boolean).join(' ');
        noteBox(s, { charac: mergeN('charac'), issues: mergeN('issues'), hindering: mergeN('hindering'), actions: mergeN('actions'), facilitating: mergeN('facilitating'), highlights: mergeN('highlights') }, 3.25, 1.3);
      } else if (id === 'awards' || id === 'stake' || id === 'mooe') {
        if (id !== 'awards') continue; // drawn together
        s = contentSlide('Awards, Stakeholders & MOOE', 'QUALITY · EQUITY');
        const aw = R.kpi.awards || {};
        const rows = [[th('Awardee')].concat(P.AW_LV_NAME.map(th)).concat([th('Total')])].concat(P.AW_ROWS.map(rw => [td(P.AW_ROW_NAME[rw])].concat(P.AW_LV.map(l => numCell(aw[rw + '.' + l]))).concat([td(fmt(T.awards[rw]), { bold: true, align: 'right' })])));
        s.addTable(rows, Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 6.0, fontSize: 8.5 }));
        s.addText([{ text: fmt(T.stake.count) + '\n', options: { fontSize: 26, bold: true, color: BLUE } }, { text: 'stakeholders participated\n', options: { fontSize: 9, color: MUTED } }, { text: peso(T.stake.amount), options: { fontSize: 13, bold: true, color: INK } }, { text: ' in donations', options: { fontSize: 9, color: MUTED } }], { x: 6.6, y: 0.8, w: 3.1, h: 1.15, align: 'center', fontFace: FONT, fill: { color: 'F7F9FD' } });
        const liq = district ? `${T.mooe.liquidated}/${recs.length}` : (T.mooe.liquidated ? '100%' : '0%');
        s.addText([{ text: liq + '\n', options: { fontSize: 26, bold: true, color: (district ? T.mooe.liquidated === recs.length : T.mooe.liquidated) ? '2E7D32' : RED } }, { text: district ? 'schools with liquidated MOOE' : 'MOOE liquidated' + (T.mooe.remarks ? '\n' + T.mooe.remarks : ''), options: { fontSize: 9, color: MUTED } }], { x: 6.6, y: 2.05, w: 3.1, h: 1.05, align: 'center', fontFace: FONT, fill: { color: 'F7F9FD' } });
        s.addText([{ text: fmt(T.awards.total), options: { bold: true, color: RED } }, { text: ' total awards this quarter', options: { color: INK } }], { x: 0.35, y: 2.75, w: 6.0, h: 0.35, fontFace: FONT, fontSize: 11 });
        const nn = ['awards', 'stake', 'mooe'].map(notesOf); const mergeN = f => nn.map(x => x[f]).filter(Boolean).join(' ');
        noteBox(s, { charac: mergeN('charac'), issues: mergeN('issues'), hindering: mergeN('hindering'), actions: mergeN('actions'), facilitating: mergeN('facilitating'), highlights: mergeN('highlights') }, 3.25, 1.3);
      }
    }

    /* 3. Narrative sections in memo order (Reporting Proper) */
    const S = id => district ? recs.flatMap(r => (r.sections[id] || []).map(x => Object.assign({ _school: r.school }, x))) : ((recs[0].sections || {})[id] || []);
    const has = id => prof.sections.some(([sid]) => sid === id);
    // Summary
    sectionSlide('Summary of Accomplishments');
    if (district && P._acc) { // same figures as the District Accomplishment Report (section B)
      const A = P._acc, F = ['outTarget', 'outAcc', 'actTarget', 'actAcc', 'finTarget', 'finAcc'];
      const per = recs.map(r => ({ r, ...A.schoolSummary(r, []) }));
      const add = (a, v) => { F.forEach(f => a[f] += (v && v[f]) || 0); return a; };
      const zero = () => ({ outTarget: 0, outAcc: 0, actTarget: 0, actAcc: 0, finTarget: 0, finAcc: 0 });
      const byKra = A.KRAS.map((name, i) => ({ name, v: per.reduce((a, x) => add(a, x.by[i]), zero()) }));
      const oth = per.reduce((a, x) => x.other.reduce(add, a), zero());
      if (F.some(f => oth[f])) byKra.push({ name: 'Other KRAs/Programs', v: oth });
      const tot = byKra.reduce((a, k) => add(a, k.v), zero());
      const line = (label, v, bold) => [td(label, { bold: true }), numCell(v.outTarget), numCell(v.outAcc), numCell(v.actTarget), numCell(v.actAcc), td(peso(v.finTarget), { align: 'right', bold }), td(peso(v.finAcc), { align: 'right', bold }), td(pct(v.outAcc, v.outTarget), { align: 'center', bold }), td(pct(v.finAcc, v.finTarget), { align: 'center', bold })];
      const head = (first) => [th(first), th('Outputs target'), th('Outputs acc.'), th('Activities target'), th('Activities acc.'), th('Financial target'), th('Financial acc.'), th('% phys.'), th('% fin.')];
      const colW = [2.1, 0.8, 0.8, 0.85, 0.85, 1.2, 1.2, 0.75, 0.75];
      { const s = contentSlide('Summary of Accomplishments by KRA', prof.label);
        s.addTable([head('KRA / Program')].concat(byKra.map(k => line(k.name, k.v)), [line('TOTAL', tot, true)]), Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 9.3, colW }));
        s.addText(`${recs.filter(r => (r.sections.summary || []).length).length} schools · Physical: ${pct(tot.outAcc, tot.outTarget)} of outputs · ${pct(tot.actAcc, tot.actTarget)} of activities   |   Financial: ${pct(tot.finAcc, tot.finTarget)} utilized`, { x: 0.35, y: 4.55, w: 9.3, h: 0.3, fontFace: FONT, fontSize: 10, bold: true, color: BLUE }); }
      { const s = contentSlide('Summary of Accomplishments per School', prof.label);
        const rows = per.map(x => line(x.r.school, x.by.concat(x.other).reduce(add, zero())));
        s.addTable([head('School')].concat(rows, [line('TOTAL', tot, true)]), Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 9.3, colW, fontSize: rows.length > 12 ? 7.5 : 8.5 })); }
    } else { const s = contentSlide('Summary of Accomplishments', prof.label);
      let rows;
      const head = [th(district ? 'School' : 'KRA / Program'), th('Outputs target'), th('Outputs acc.'), th('Activities target'), th('Activities acc.'), th('Financial target'), th('Financial acc.')];
      if (district) rows = recs.map(r => { const l = r.sections.summary || []; const sm = k => l.reduce((a, b) => a + n(b[k]), 0); return [td(r.school, { bold: true }), numCell(sm('outTarget')), numCell(sm('outAcc')), numCell(sm('actTarget')), numCell(sm('actAcc')), td(peso(sm('finTarget')), { align: 'right' }), td(peso(sm('finAcc')), { align: 'right' })]; });
      else rows = S('summary').map(x => [td(x.kra, { bold: true }), numCell(x.outTarget), numCell(x.outAcc), numCell(x.actTarget), numCell(x.actAcc), td(peso(x.finTarget), { align: 'right' }), td(peso(x.finAcc), { align: 'right' })]);
      const all = district ? recs.flatMap(r => r.sections.summary || []) : S('summary'); const sm = k => all.reduce((a, b) => a + n(b[k]), 0);
      rows.push([td('TOTAL', { bold: true }), numCell(sm('outTarget')), numCell(sm('outAcc')), numCell(sm('actTarget')), numCell(sm('actAcc')), td(peso(sm('finTarget')), { align: 'right', bold: true }), td(peso(sm('finAcc')), { align: 'right', bold: true })]);
      s.addTable([head].concat(rows), Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 9.3, colW: [2.7, 0.95, 0.95, 0.95, 0.95, 1.4, 1.4] }));
      s.addText(`Physical: ${pct(sm('outAcc'), sm('outTarget'))} of outputs · ${pct(sm('actAcc'), sm('actTarget'))} of activities   |   Financial: ${pct(sm('finAcc'), sm('finTarget'))} utilized`, { x: 0.35, y: 4.55, w: 9.3, h: 0.3, fontFace: FONT, fontSize: 10, bold: true, color: BLUE }); }
    // Top 3
    sectionSlide('Top Three Highlights of Targets and Accomplishments');
    if (district) {
      const s = contentSlide('Top Three Highlights per School', prof.label);
      const rows = recs.filter(r => (r.sections.top3 || []).length).map(r => [td(r.school, { bold: true })].concat([0, 1, 2].map(i => { const x = (r.sections.top3 || [])[i]; return td(x ? clean(x.actual || x.target) : ''); })));
      s.addTable([[th('School'), th('Highlight 1'), th('Highlight 2'), th('Highlight 3')]].concat(rows.length ? rows : [[td('(none encoded)'), td(''), td(''), td('')]]), Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 9.3, colW: [1.8, 2.5, 2.5, 2.5], fontSize: 8.5 }));
    } else { const items = S('top3').slice(0, 3);
      const s = contentSlide('Top Three Highlights', prof.label);
      (items.length ? items : [{ target: '(none encoded)', actual: '' }]).forEach((x, i) => {
        const y = 0.85 + i * 1.22;
        s.addText(String(i + 1), { x: 0.35, y, w: 0.55, h: 0.55, shape: pptx.ShapeType.ellipse, fill: { color: RED }, color: 'FFFFFF', bold: true, fontSize: 18, align: 'center', fontFace: FONT });
        s.addText([{ text: 'Target: ', options: { bold: true, color: BLUE } }, { text: clean(x.target) + '\n' }, { text: 'Accomplishment: ', options: { bold: true, color: BLUE } }, { text: clean(x.actual) }], { x: 1.05, y: y - 0.05, w: 8.6, h: 1.1, fontFace: FONT, fontSize: 11, color: INK, valign: 'top', fill: { color: 'F7F9FD' }, margin: 6, fit: 'shrink' });
      }); }
    const tableSection = (sid, title, colsDef) => {
      const list = S(sid); if (!has(sid) && !list.length) return;
      const s = contentSlide(title, prof.label);
      const head = (district ? [th('School')] : []).concat(colsDef.map(c => th(c[1])));
      const rows = (list.length ? list : [{}]).map(x => (district ? [td(x._school || '', { bold: true })] : []).concat(colsDef.map(c => td(x[c[0]]))));
      s.addTable([head].concat(rows), Object.assign({}, tableOpts, { x: 0.35, y: 0.8, w: 9.3, fontSize: 8.5 }));
    };
    if (has('good')) { sectionSlide('Good Practices and Innovations'); tableSection('good', 'Good Practices and Innovations', P.SECTIONS.good.cols); }
    sectionSlide('Issues and Concerns');
    if (has('issues')) tableSection('issues', 'Issues and Concerns', P.SECTIONS.issues.cols);
    if (has('gaps') || S('gaps').length) tableSection('gaps', 'Gaps / Pressing Concerns for Top Management', P.SECTIONS.gaps.cols);
    if (has('underOver')) tableSection('underOver', 'Reasons for Under/Over-achievement', P.SECTIONS.underOver.cols);
    // Insights
    sectionSlide('Insights / Lessons Gained');
    { const list = S('insights').filter(x => clean(x.text)); const s = contentSlide('Insights / Lessons Gained', prof.label);
      const items = (list.length ? list : [{ text: '(none encoded)' }]).slice(0, 10);
      s.addText(items.map((x, i) => ({ text: (x._school ? x._school + ': ' : '') + clean(x.text), options: { bullet: { type: 'number' }, breakLine: true } })), { x: 0.5, y: 0.85, w: 9.1, h: 3.8, fontFace: FONT, fontSize: items.length > 6 ? 11 : 13, color: INK, valign: 'top', paraSpaceAfter: 6, fit: 'shrink' }); }
    // Validation-only parts (memo: not included in Reporting Proper)
    if (has('wfp') || has('catchup')) {
      sectionSlide('For Validation Only', 'WFP/AIP & PPAs Implementation and Catch-up Plan — not presented during the Reporting Proper');
      if (has('wfp')) tableSection('wfp', 'WFP/AIP and PPAs Implementation', P.SECTIONS.wfp.cols.filter(c => ['kra', 'output', 'activity', 'physTarget', 'finTarget', 'physAcc', 'finAcc', 'movs'].includes(c[0])));
      if (has('catchup')) tableSection('catchup', 'Catch-up Plan', P.SECTIONS.catchup.cols);
    }
    // Photos with captions
    const photos = (opts.photos || []).map(ph => typeof ph === 'string' ? { data: ph, caption: '' } : ph).filter(ph => ph && ph.data).slice(0, 12);
    for (let k = 0; k < photos.length; k += 6) {
      const s = contentSlide(`${prof.ordinal} Quarter in Pictures`, prof.label);
      photos.slice(k, k + 6).forEach((ph, i) => {
        const x = 0.35 + (i % 3) * 3.12, y = 0.8 + Math.floor(i / 3) * 2.05;
        s.addImage({ data: ph.data, x, y, w: 3.0, h: 1.62, sizing: { type: 'cover', w: 3.0, h: 1.62 } });
        if (ph.caption) s.addText(ph.caption, { x, y: y + 1.63, w: 3.0, h: 0.36, fontFace: FONT, fontSize: 7.5, italic: true, color: INK, valign: 'top', fit: 'shrink', margin: 1 });
      });
    }
    // Thank you
    { const s = pptx.addSlide(); if (BG.thanks) s.background = { data: BG.thanks };
      if (logo) s.addImage({ data: logo, x: 4.55, y: 0.75, w: 0.9, h: 0.9, sizing: { type: 'contain', w: 0.9, h: 0.9 } });
      s.addText('Thank you!', { x: 0.5, y: 1.7, w: 9, h: 1, fontFace: FONT, fontSize: 40, bold: true, color: BLUE, align: 'center' });
      s.addText(who + '\n' + (district ? 'Schools Division of Aklan' : 'District of ' + recs[0].district + ' · Schools Division of Aklan'), { x: 0.5, y: 2.7, w: 9, h: 0.7, fontFace: FONT, fontSize: 12, color: INK, align: 'center' }); }
    return pptx;
  }

  /* ======================================================= WORD DOCUMENTS */
  function D() { return g.docx; }
  const para = (text, o) => { const d = D(); o = o || {}; return new d.Paragraph({ alignment: o.align, spacing: { after: o.after == null ? 80 : o.after, before: o.before || 0 }, children: [].concat(text).map(t => typeof t === 'string' ? new d.TextRun({ text: t, bold: o.bold, italics: o.italic, size: o.size || 22, font: 'Arial' }) : t) }); };
  const run = (t, o) => new (D().TextRun)(Object.assign({ text: t, font: 'Arial', size: 22 }, o || {}));
  function cell(text, o) {
    const d = D(); o = o || {};
    const lines = String(text == null ? '' : text).split('\n');
    return new d.TableCell({ columnSpan: o.span, width: o.w ? { size: Math.round(o.w * 100.4), type: d.WidthType.DXA } : undefined, shading: o.fill ? { fill: o.fill, type: d.ShadingType.CLEAR, color: 'auto' } : undefined, verticalAlign: d.VerticalAlign.CENTER,
      children: lines.map(l => new d.Paragraph({ alignment: o.center ? d.AlignmentType.CENTER : undefined, children: [run(l, { bold: o.bold, size: o.size || 20, italics: o.italic })] })) });
  }
  const table = (rows, pcts) => { const d = D(); pcts = pcts || [100]; return new d.Table({ width: { size: 10040, type: d.WidthType.DXA }, layout: d.TableLayoutType.FIXED, columnWidths: pcts.map(p => Math.round(p * 100.4)), rows: rows.map(r => new d.TableRow({ children: r })) }); };
  function dataBytes(dataUrl) { const b = atob(String(dataUrl).split(',')[1] || ''); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; }
  function imgRun(dataUrl, w, h) { try { return new (D().ImageRun)({ data: dataBytes(dataUrl), transformation: { width: w, height: h } }); } catch (e) { return run(''); } }
  function photoGrid(photos) {
    const d = D(); const list = (photos || []).map(ph => typeof ph === 'string' ? { data: ph, caption: '' } : ph).filter(p => p && p.data).slice(0, 6);
    if (!list.length) return [];
    const rows = []; for (let i = 0; i < list.length; i += 2) rows.push(list.slice(i, i + 2));
    return [new d.Table({ width: { size: 10040, type: d.WidthType.DXA }, layout: d.TableLayoutType.FIXED, columnWidths: [5020, 5020], rows: rows.map(r => new d.TableRow({ children: [0, 1].map(j => new d.TableCell({ width: { size: 5020, type: d.WidthType.DXA }, children: r[j] ? [new d.Paragraph({ alignment: d.AlignmentType.CENTER, children: [imgRun(r[j].data, 300, 190)] }), new d.Paragraph({ alignment: d.AlignmentType.CENTER, children: [run(r[j].caption || '', { italics: true, size: 16 })] })] : [new d.Paragraph('')] })) })) })];
  }
  let LOGO = null;
  const header = () => [].concat(LOGO ? [new (D().Paragraph)({ alignment: D().AlignmentType.CENTER, children: [imgRun(LOGO, 64, 64)] })] : []).concat([para('Republic of the Philippines', { align: D().AlignmentType.CENTER, after: 0, size: 20 }), para('Department of Education', { align: D().AlignmentType.CENTER, bold: true, after: 0 }), para('REGION VI – WESTERN VISAYAS · SCHOOLS DIVISION OF AKLAN', { align: D().AlignmentType.CENTER, size: 18, after: 200 })]);
  const doc = children => new (D().Document)({ styles: { default: { document: { run: { font: 'Arial', size: 22 } } } }, sections: [{ properties: { page: { size: { width: 12240, height: 18720 }, margin: { top: 1000, bottom: 1000, left: 1100, right: 1100 } } }, children }] });
  const longDate = s => { if (!s) return ''; const d = new Date(s + 'T00:00:00'); return isNaN(d) ? s : d.toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric' }).toUpperCase(); };

  /* M&E Tool — Enclosure No. 2. Evident/Not evident is pre-checked from what the school actually encoded; the PSDS confirms. */
  function buildMETool(rec, profileId, opts) {
    const d = D(), prof = P.PROFILES[profileId]; opts = opts || {}; LOGO = opts.logo || null;
    const comp = P.completeness(rec), done = k => (comp.items.find(i => i.key === k) || {}).done;
    const sec = k => (rec.sections[k] || []).length > 0;
    const allK = prof.kpis.every(id => done('kpi:' + id));
    const ev = b => b ? ['/', ''] : ['', '/'];
    const items = [
      ['A. MEA Preparation', null],
      ['1. Issuance of Memo regarding the School PIRPA indicating the following:', rec.conduct.memo],
      ['   a. Purpose/s of PIRPA', rec.conduct.memo], ['   b. Expected Output/s', rec.conduct.memo], ['   c. Committee specific for the activity', rec.conduct.memo],
      ['2. Accomplished Quarterly Accomplishment Template', allK],
      ['   A. Status of Performance Indicators', allK], ['   – Summary of Accomplishment', sec('summary')], ['   – Actual Accomplishment', sec('wfp')], ['   – Unaccomplished Activities', sec('catchup') || sec('underOver')],
      ['   B. Top three highlights of Targets and Accomplishments', sec('top3')], ['   – Gaps/Pressing Concerns that Need to be Addressed by Top Management', sec('issues') || sec('gaps')], ['   – Insights/Lessons Gained', sec('insights')],
      ['   C. PPAs Implementation', sec('wfp')],
      ['B. PIRPA Proper', null],
      ['1. Sharing of best practices', sec('good') || Object.values(rec.notes || {}).some(x => x.facilitating)],
      ['2. Presentation of the following:', true],
      ['   a. Analysis of KPIs', allK], ['   b. Summary of Accomplishments', sec('summary')], ['   c. Top three Highlights of Targets and Accomplishments', sec('top3')], ['   d. Gaps/Pressing Concerns that Need to be Addressed by Top Management', sec('issues') || sec('gaps')], ['   e. Insights/Lessons Gained', sec('insights')],
      ['3. Others (pls. specify)', null],
      ['C. Post PIRPA', null],
      ['1. WFP/AIP Adjustment', rec.conduct.wfpAdjusted], ['2. Harvesting of PMIS accomplishment for the quarter (if applicable)', rec.conduct.pmis], ['3. Presence of Minutes', rec.conduct.minutes], ['4. Consolidated KPIs/Performance indicators for the quarter', allK], ['5. Submission of PIRPA Reports', rec.status === 'submitted' || rec.status === 'validated']
    ];
    const rows = [[cell('', { bold: true, w: 58 }), cell('Evident', { bold: true, center: true, w: 10 }), cell('Not Evident', { bold: true, center: true, w: 10 }), cell('Remarks', { bold: true, center: true, w: 22 })]]
      .concat(items.map(([t, v]) => v === null ? [cell(t, { bold: true, fill: 'E8EEF8' }), cell('', { fill: 'E8EEF8' }), cell('', { fill: 'E8EEF8' }), cell('', { fill: 'E8EEF8' })] : [cell(t), cell(ev(!!v)[0], { center: true, bold: true }), cell(ev(!!v)[1], { center: true, bold: true }), cell('')]));
    const kids = header().concat([
      para(`${prof.ordinal.toUpperCase()} QUARTER ${opts.schools ? 'DISTRICT ' : ''}PROGRAM IMPLEMENTATION REVIEW AND PERFORMANCE ASSESSMENT / MONITORING, EVALUATION AND ADJUSTMENT`, { align: d.AlignmentType.CENTER, bold: true }),
      para('M&E TOOL', { align: d.AlignmentType.CENTER, bold: true, after: 200 }),
      para('Basic Information:', { bold: true }),
      table([[cell('School:', { bold: true, w: 18 }), cell(rec.schoolFull.toUpperCase(), { w: 32 }), cell('Inclusive Date/s of SPIRPA/MEA:', { bold: true, w: 22 }), cell(longDate(rec.conduct.date), { w: 28 })],
        [cell('District:', { bold: true }), cell(rec.district), cell('Venue:', { bold: true }), cell(rec.conduct.venue)],
        [cell(opts.schools ? 'Total Number of Schools Participated:' : 'Total Number of Schools Participated:', { bold: true }), cell(String(opts.schools || 1)), cell('Total Number of Participants:', { bold: true }), cell(rec.conduct.participants)],
        [cell('Mode of Delivery:', { bold: true }), cell(rec.conduct.mode, { span: 3 })]], [18, 32, 22, 28]),
      para('', { after: 120 }), table(rows, [58, 10, 10, 22]), para('', { after: 120 }),
      para('Pictures:', { bold: true, before: 60 }), ...(photoGrid(opts.photos).length ? photoGrid(opts.photos) : [para('(Kindly attach pictures)', { italic: true })]), para('', { after: 120 }),
      table([
        [cell('General Observations:\n' + (rec.monitor.observations || '\n\n'))], [cell('Recommendation/s:\n' + (rec.monitor.recommendations || '\n\n'))]], [100]),
      para('', { after: 120 }),
      table([[cell('Monitored by:\n\n' + ((rec.monitor.by || rec.people.psds || '').toUpperCase()) + '\n' + (rec.people.psdsPos || 'Name & Signature/Position'), { w: 60 }), cell('Date:\n\n' + longDate(rec.monitor.date || rec.conduct.date), { w: 40 })]], [60, 40]),
      para('Note: Evident / Not evident marks were pre-filled from the encoded PIRPA data. The monitor confirms or changes them.', { italic: true, size: 16, before: 120 })
    ]);
    return doc(kids);
  }

  /* Validation Checklist — KRAs and MOVs drawn from the WFP/PPAs and Summary rows */
  function buildValidation(rec, profileId, opts) {
    const d = D(), prof = P.PROFILES[profileId]; LOGO = (opts || {}).logo || null;
    const wfp = rec.sections.wfp || [];
    const kras = Array.from(new Set(wfp.map(x => clean(x.kra)).filter(Boolean).concat((rec.sections.summary || []).map(x => clean(x.kra)).filter(Boolean))));
    const krows = [];
    (kras.length ? kras : ['INSTRUCTIONAL LEADERSHIP', 'LEARNING ENVIRONMENT', 'HUMAN RESOURCE MANAGEMENT AND DEVELOPMENT', "PARENTS' INVOLVEMENT AND COMMUNITY PARTNERSHIP", 'SCHOOL LEADERSHIP, MANAGEMENT AND OPERATIONS']).forEach(k => {
      krows.push([cell(k, { bold: true, fill: 'E8EEF8' }), cell('', { fill: 'E8EEF8' }), cell('', { fill: 'E8EEF8' }), cell('', { fill: 'E8EEF8' }), cell('', { fill: 'E8EEF8' })]);
      const acts = wfp.filter(x => clean(x.kra) === k);
      (acts.length ? acts : [{}, {}]).forEach(a => krows.push([cell([a.output, a.activity].filter(Boolean).join(' – ')), cell(a.movs ? '/  ' + a.movs : ''), cell(''), cell(''), cell('')]));
    });
    const sec = k => (rec.sections[k] || []).length > 0;
    const proper = [['Analysis of KPIs', P.completeness(rec).items.filter(i => i.key.startsWith('kpi:')).every(i => i.done)], ['Summary of Accomplishment', sec('summary')], ['Top Three Highlights of Targets and Accomplishments', sec('top3')], ['Gaps/Pressing Concerns that Need to be Addressed by the Top Management', sec('issues') || sec('gaps')], ['Insights and Lessons Gained', sec('insights')], ['Other Available Relevant Data and MOV', false], ['Suggestions/Recommendations', !!rec.monitor.recommendations]];
    const kids = header().concat([
      para('VALIDATION CHECKLIST', { align: d.AlignmentType.CENTER, bold: true, after: 200 }),
      para('BASIC INFORMATION:', { bold: true }),
      ...[['School/Functional Division', rec.schoolFull.toUpperCase()], ['District', rec.district], ['Inclusive Date/s of MEA', longDate(rec.conduct.date)], ['Venue', rec.conduct.venue], ['Date of Validation', longDate(rec.monitor.date)], ['Validators', rec.monitor.by || rec.people.psds], ['Quarter', prof.label]].map(([a, b]) => para([run(a + ': ', { italics: true }), run(b || '')], { after: 40 })),
      para('', { after: 100 }),
      table([[cell('KRA & Activity (AIP based)', { bold: true, w: 34 }), cell('Available (/) (List down the MOVs)', { bold: true, w: 26 }), cell('Not Available (x)', { bold: true, w: 10 }), cell('Remarks (Accepted, Not Accepted, For Submission)', { bold: true, w: 15 }), cell('Agreement(s)', { bold: true, w: 15 })]].concat(krows), [34, 26, 10, 15, 15]),
      para('', { after: 100 }),
      table([[cell('II. MEA Reporting Proper', { bold: true, w: 34 }), cell('Available (/)', { bold: true, w: 26 }), cell('Not Available (x)', { bold: true, w: 10 }), cell('Remarks', { bold: true, w: 15 }), cell('Agreement(s)', { bold: true, w: 15 })]].concat(proper.map(([t, v]) => [cell(t), cell(v ? '/' : '', { center: true }), cell(v ? '' : 'x', { center: true }), cell(''), cell('')])), [34, 26, 10, 15, 15]),
      para('', { after: 200 }),
      para('Prepared by: (Name and Signature and Position of Validating Team)', { size: 20 }),
      para('\n' + (rec.monitor.by || rec.people.psds || '').toUpperCase() + '      ______________________      ________________', { before: 300 }),
      para('(Note: The signed, accomplished Validation Tool shall be submitted to the TWG)', { italic: true, size: 18 })
    ]);
    return doc(kids);
  }

  /* Post-PIRPA report — generic text filled with this school's own names, numbers and dates (js/narrative.js) */
  const draftPost = (rec, profileId, extra, prof) => P.NARR.draftPost(Object.assign({}, rec, { quarter: profileId }), prof, extra);
  function buildPost(rec, profileId, opts) {
    opts = opts || {}; const d = D(), prof = P.PROFILES[profileId]; LOGO = opts.logo || null;
    const p = Object.assign(draftPost(rec, profileId, opts.extra, opts.profile), Object.fromEntries(Object.entries(rec.post || {}).filter(([, v]) => clean(v))));
    const block = (title, text) => [para(title, { bold: true, before: 160 })].concat(String(text).split('\n').map(l => para(l, { after: 40 })));
    const kids = header().concat([
      para('POST PIRPA REPORT', { align: d.AlignmentType.CENTER, bold: true, after: 200 }),
      para([run('Name of Activity: ', { italics: true }), run(`${prof.ordinal} Quarter ${opts.extra && opts.extra.schools ? 'District' : 'School'} Monitoring, Evaluation and Adjustment (PIRPA/MEA)`, { underline: {} })]),
      para([run('Date: ', { italics: true }), run(longDate(rec.conduct.date), { underline: {} })]),
      para([run('Venue: ', { italics: true }), run(rec.conduct.venue || '', { underline: {} })]),
      para([run('School/District/SDO: ', { italics: true }), run(opts.extra && opts.extra.schools ? `District of ${rec.district}/Aklan` : `${rec.schoolFull}/${rec.district}/Aklan`, { underline: {} })]),
      ...block('INTRODUCTION', p.intro), ...block('SCOPE OF THE ACTIVITY', p.scope), ...block('METHODOLOGY USED IN THE WHOLE MEA PROCESS', p.method),
      ...block('FINDINGS (DATA PRESENTATION AND DATA ANALYSIS)', p.findings), ...block('SUMMARY', p.summary), ...block('RECOMMENDATIONS', p.recommendations),
      ...(photoGrid(opts.photos).length ? [para('DOCUMENTATION', { bold: true, before: 200 })].concat(photoGrid(opts.photos)) : []),
      para('Prepared by:', { before: 300 }), para((rec.people.preparer || rec.people.head || '').toUpperCase(), { bold: true, before: 300, after: 0 }), para(rec.people.preparerPos || rec.people.headPos || '')
    ]);
    return doc(kids);
  }

  /* District as one record (numbers rolled up, picked narrative items), for the optional district M&E tool and Post-PIRPA */
  function districtRecord(recs, drec, profileId) {
    const R = rollup(recs); const dr = drec || {};
    const sec = {}; recs.forEach(r => Object.entries(r.sections || {}).forEach(([k, list]) => { sec[k] = (sec[k] || []).concat((list || []).map(x => Object.assign({}, x))); }));
    return Object.assign(P.blankRecord({ id: 'D-' + (recs[0] || {}).district, name: 'District of ' + (recs[0] || {}).district, full: 'District of ' + titleCase((recs[0] || {}).district), district: (recs[0] || {}).district, levels: 'IS' }, profileId),
      { kpi: R.kpi, notes: {}, sections: sec, conduct: Object.assign({ date: '', venue: '', participants: '', mode: 'Face-to-face' }, dr.conduct || {}), people: Object.assign({ head: '', headPos: 'Public Schools District Supervisor', psds: '', psdsPos: '' }, dr.people || {}), monitor: Object.assign({ observations: '', recommendations: '', by: '', date: '' }, dr.monitor || {}), post: dr.post || {}, status: recs.every(r => r.status === 'validated') ? 'validated' : 'submitted' });
  }
  const titleCase = x => String(x || '').toLowerCase().replace(/(^|\s)([a-zñ])/g, (m, a, c) => a + c.toUpperCase());

  g.PIRPA = Object.assign(g.PIRPA, { districtRecord, buildDeck, buildMETool, buildValidation, buildPost, draftPost, rollup });
})(typeof window !== 'undefined' ? window : globalThis);
